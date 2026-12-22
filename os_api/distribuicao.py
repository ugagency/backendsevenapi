"""Divisao dos itens entre cotadores: quem distribui (Administrador, Supervisor) escolhe para quem vai cada item,
na mao ou em rodizio automatico. O responsavel e itens.responsavel_id; quem assume a cotacao tambem vira responsavel."""
import hmac
import os
from typing import List, Optional

from fastapi import APIRouter, Depends, Header, HTTPException
from pydantic import BaseModel

from . import db
from .acesso import UsuarioOS, exigir
from .auditoria import auditar
from .comum import lista, origem, um

PERFIS_QUE_COTAM = ("administrador", "supervisor", "cotacao")


class Distribuir(BaseModel):
    item_ids: List[int]
    user_id: Optional[str] = None  # None tira o responsavel


class DistribuirAuto(BaseModel):
    user_ids: List[str]
    conta: Optional[int] = None
    aba: Optional[str] = None
    redistribuir: bool = False  # True: inclui itens que ja tem responsavel (ainda a cotar)
    manter_no_dia: bool = True  # True: grava a equipe do dia e os itens novos do dia seguem a mesma regra sozinhos


def _equipe(conn):
    return lista(conn, """select u.user_id::text user_id, coalesce(nullif(u.nome, ''), u.email) nome, u.perfil, u.nome_real,
                                 coalesce(array_agg(uc.conta_id) filter (where uc.conta_id is not null), '{}') contas
                          from usuarios u left join usuario_contas uc on uc.user_id = u.user_id
                          where u.ativo and u.perfil = any(%s) group by 1, 2, 3, 4 order by 2""", (list(PERFIS_QUE_COTAM),))


def ve_nome_real(u) -> bool:
    """So o administrador ve quem e cada acesso (Portal1, Portal2...)."""
    return u.perfil == "administrador"


def hoje(conn):
    return um(conn, "select (now() at time zone 'America/Sao_Paulo')::date d")["d"]


def nome_grupo(g: str) -> str:
    return f"Evento {g[7:]} (sem marca)" if g.startswith("evento:") else g


# grupo do item: a marca (fabricante do produto, normalizado); sem marca, o proprio evento fica junto
GRUPO_SQL = """coalesce(nullif(upper(regexp_replace(trim(p.fabricante), '\\s+', ' ', 'g')), ''), 'evento:' || i.numero_evento)"""


# Valores que o robo grava em public.eventos_coletados.proposta_obrigatoria quando o evento exige anexo de proposta.
# to_jsonb evita erro se a coluna ainda nao existir no banco.
PROPOSTAS_OBRIGATORIAS = ("Tecnica", "Comercial", "Tecnica e Comercial")


def eventos_com_proposta(conn, numeros) -> set:
    if not numeros:
        return set()
    return {r["numero_evento"] for r in lista(conn, """select distinct e.numero_evento from public.eventos_coletados e
               where e.numero_evento = any(%s) and to_jsonb(e)->>'proposta_obrigatoria' = any(%s)""",
                                              (list(numeros), list(PROPOSTAS_OBRIGATORIAS)))}


def destino_proposta(conn):
    """(user_id, nome) de quem recebe os eventos com proposta obrigatoria, ou None se nao configurado ou inativo."""
    r = um(conn, """select u.user_id::text user_id, coalesce(nullif(u.nome, ''), u.email) nome from parametros p
                    join usuarios u on u.user_id::text = p.valor->>'user_id' and u.ativo
                    where p.chave = 'distribuicao.proposta_obrigatoria'""")
    return (r["user_id"], r["nome"]) if r else None


def distribuir_por_marca(conn, pessoas, dia, por=None, contas_visiveis=None, conta=None, aba=None, redistribuir=False):
    """O evento inteiro vai para uma pessoa so (a Seven cota a cotacao completa). A marca do evento e a que tem mais
    itens nele; no mesmo dia, os eventos da mesma marca vao para a mesma pessoa. Uma marca nova no dia vai para quem tem
    menos itens hoje, evitando quem ficou com ela ontem (para a marca rodar entre a equipe). Respeita as filiais."""
    cond = ["i.andamento = 'a_cotar'", "(i.prazo is null or i.prazo >= %s)"]
    par = [dia]
    if contas_visiveis is not None:
        cond.append("i.contas && %s::bigint[]"); par.append(contas_visiveis)
    if not redistribuir:
        cond.append("i.responsavel_id is null")
    if conta:
        cond.append("%s = any(i.contas)"); par.append(conta)
    if aba:
        cond.append("i.aba = %s"); par.append(aba)
    itens = lista(conn, f"""select i.id, i.contas, i.numero_evento, {GRUPO_SQL} grupo from itens i join produtos p on p.id = i.produto_id
                            where {' and '.join(cond)} order by i.prazo nulls last, i.id""", par)
    eventos = {}
    for it in itens:
        eventos.setdefault(it["numero_evento"], []).append(it)
    # evento com proposta obrigatoria (tecnica e/ou comercial) vai inteiro para a pessoa definida em Parametros,
    # fora da divisao entre a equipe
    para_proposta, com_proposta = destino_proposta(conn), {}
    if para_proposta and eventos:
        marcados = eventos_com_proposta(conn, list(eventos))
        com_proposta = {ev: eventos.pop(ev) for ev in marcados if ev in eventos}
    ids_pessoas = {p["user_id"] for p in pessoas}
    acesso = {p["user_id"]: set(p["contas"]) for p in pessoas}
    nomes = {p["user_id"]: p["nome"] for p in pessoas}

    def marca_do_evento(its):
        cont = {}
        for it in its:
            if not it["grupo"].startswith("evento:"):
                cont[it["grupo"]] = cont.get(it["grupo"], 0) + 1
        return min(cont, key=lambda g: (-cont[g], g)) if cont else its[0]["grupo"]

    # item novo de um evento que ja esta com alguem fica com essa pessoa (o evento nao se divide)
    dono_evento = {}
    if eventos and not redistribuir:
        for r in lista(conn, """select numero_evento, responsavel_id::text user_id, count(*) n from itens
                                where numero_evento = any(%s) and responsavel_id is not null
                                  and andamento in ('a_cotar', 'em_cotacao', 'enviada')
                                group by 1, 2 order by 1, 3 desc""", (list(eventos),)):
            dono_evento.setdefault(r["numero_evento"], r["user_id"])
    grupos = {}
    for ev, its in eventos.items():
        grupos.setdefault(marca_do_evento(its), []).append(ev)
    if redistribuir and grupos:
        conn.execute("delete from distribuicao_grupo_dia where dia = %s and grupo = any(%s)", (dia, list(grupos)))
    dono_hoje = {r["grupo"]: r["user_id"] for r in lista(conn, "select grupo, user_id::text user_id from distribuicao_grupo_dia where dia = %s", (dia,))}
    dono_ontem = {r["grupo"]: r["user_id"] for r in lista(conn, "select grupo, user_id::text user_id from distribuicao_grupo_dia where dia = %s::date - 1", (dia,))}
    carga = {p["user_id"]: 0 for p in pessoas}
    for r in lista(conn, "select user_id::text user_id, sum(itens) n from distribuicao_grupo_dia where dia = %s group by 1", (dia,)):
        if r["user_id"] in carga:
            carga[r["user_id"]] = int(r["n"])
    por_pessoa = {p["user_id"]: [] for p in pessoas}
    sem_ninguem, marcas_novas = 0, 0

    def atende(uid, its):
        return all(set(it["contas"]) & acesso[uid] for it in its)

    def escolher(its, ontem):
        aptos = [uid for uid in carga if atende(uid, its)]
        if not aptos:
            aptos = [uid for uid in carga if any(set(it["contas"]) & acesso[uid] for it in its)]
        # quem ficou com a marca ontem so leva de novo se os outros ja estiverem bem mais cheios hoje
        return min(aptos, key=lambda uid: (carga[uid] + (len(its) if uid == ontem else 0), nomes[uid])) if aptos else None

    def entregar(uid, its, g):
        meus = [it for it in its if set(it["contas"]) & acesso[uid]]
        nonlocal sem_ninguem
        for it in its:
            if it in meus:
                continue
            outro = escolher([it], None)  # item de filial que a pessoa nao atende
            if outro:
                por_pessoa[outro].append(it["id"]); carga[outro] += 1
            else:
                sem_ninguem += 1
        if meus:
            por_pessoa[uid].extend(it["id"] for it in meus)
            carga[uid] += len(meus)
            conn.execute("""insert into distribuicao_grupo_dia (dia, grupo, user_id, itens) values (%s, %s, %s, %s)
                            on conflict (dia, grupo) do update set user_id = excluded.user_id,
                              itens = case when distribuicao_grupo_dia.user_id = excluded.user_id
                                           then distribuicao_grupo_dia.itens + excluded.itens else excluded.itens end""",
                         (dia, g, uid, len(meus)))

    total = lambda g: sum(len(eventos[ev]) for ev in grupos[g])
    # marcas que ja tem dono hoje primeiro; as novas, da maior para a menor, para equilibrar melhor
    ordem = sorted(grupos, key=lambda g: (g not in dono_hoje or dono_hoje[g] not in ids_pessoas, -total(g), g))
    for g in ordem:
        dono = dono_hoje.get(g) if dono_hoje.get(g) in ids_pessoas else None
        for ev in grupos[g]:
            its = eventos[ev]
            anterior = dono_evento.get(ev)
            if anterior in ids_pessoas and atende(anterior, its):
                entregar(anterior, its, g)
                continue
            if not dono:
                dono = escolher([it for e in grupos[g] for it in eventos[e]], dono_ontem.get(g))
                if dono:
                    marcas_novas += 1
            if not dono:
                sem_ninguem += len(its)
                continue
            entregar(dono if atende(dono, its) else (escolher(its, None) or dono), its, g)
    if com_proposta:
        uid, nome = para_proposta
        por_pessoa.setdefault(uid, []).extend(it["id"] for its in com_proposta.values() for it in its)
        nomes.setdefault(uid, nome)
    for uid, ids in por_pessoa.items():
        if ids:
            conn.execute("""update itens set responsavel_id = %s, distribuido_em = now(), distribuido_por = %s, atualizado_em = now()
                            where id = any(%s)""", (uid, por, ids))
    resumo = [{"nome": nomes[uid], "itens": len(ids)} for uid, ids in por_pessoa.items()]
    return {"distribuidos": sum(x["itens"] for x in resumo), "por_pessoa": resumo, "marcas_novas": marcas_novas,
            "sem_pessoa_com_acesso": sem_ninguem, "eventos_proposta_obrigatoria": len(com_proposta)}


def distribuir_novos(conn) -> dict:
    """Chamado pelo pg_cron: distribui os itens a cotar sem responsavel entre a equipe do dia, pela mesma regra."""
    d = hoje(conn)
    ids = [r["user_id"] for r in lista(conn, "select user_id::text user_id from distribuicao_equipe_dia where dia = %s", (d,))]
    pessoas = [p for p in _equipe(conn) if p["user_id"] in ids]
    if not pessoas:
        return {"distribuidos": 0, "motivo": "sem equipe do dia"}
    res = distribuir_por_marca(conn, pessoas, d)
    if res["distribuidos"]:
        auditar(conn, origem="robo", entidade="fila", acao="alterar", user_id=None,
                depois={"distribuicao_automatica": res["por_pessoa"], "equipe_do_dia": True})
    return res


def rotas_tarefas_distribuicao() -> APIRouter:
    """Chamada pelo pg_cron, sem login: protegida pelo token OS_TAREFAS_TOKEN."""
    r = APIRouter(prefix="/os")

    @r.post("/tarefas/distribuir")
    def tarefa(x_tarefa_token: str = Header(default="")):
        esperado = os.getenv("OS_TAREFAS_TOKEN", "")
        if not esperado or not hmac.compare_digest(x_tarefa_token, esperado):
            raise HTTPException(status_code=401, detail="Token invalido.")
        with db.conexao() as conn:
            return distribuir_novos(conn)

    return r


def rotas_distribuicao() -> APIRouter:
    r = APIRouter(prefix="/os")

    @r.get("/equipe")
    def equipe(u: UsuarioOS = Depends(exigir("fila.ver"))):
        with db.conexao() as conn:
            pessoas = _equipe(conn)
            abertos = {x["rid"]: x for x in lista(conn, """
                select responsavel_id::text rid, count(*) abertos, count(*) filter (where andamento = 'em_cotacao') em_cotacao
                from itens where andamento in ('a_cotar', 'em_cotacao') and (prazo is null or prazo >= current_date)
                  and responsavel_id is not null and contas && %s::bigint[] group by 1""", (list(u.contas),))}
        for p in pessoas:
            a = abertos.get(p["user_id"]) or {}
            p.update(abertos=a.get("abertos", 0), em_cotacao=a.get("em_cotacao", 0), contas=list(p["contas"]))
            if not ve_nome_real(u):
                p.pop("nome_real", None)
        return {"equipe": [p for p in pessoas if set(p["contas"]) & set(u.contas)]}

    @r.get("/listas/motivos-declinio")
    def motivos(u: UsuarioOS = Depends(exigir("fila.ver"))):
        with db.conexao() as conn:
            x = um(conn, "select valor from parametros where chave = 'listas.motivos_declinio'")
        return {"motivos": list(x["valor"]) if x and x["valor"] else []}

    @r.post("/fila/distribuir")
    def distribuir(body: Distribuir, u: UsuarioOS = Depends(exigir("fila.distribuir"))):
        if not body.item_ids:
            raise HTTPException(status_code=400, detail="Escolha ao menos um item.")
        with db.conexao() as conn:
            alvo = None
            if body.user_id:
                alvo = next((p for p in _equipe(conn) if p["user_id"] == body.user_id), None)
                if not alvo:
                    raise HTTPException(status_code=404, detail="Pessoa nao encontrada ou inativa.")
            itens = lista(conn, "select id, contas, responsavel_id from itens where id = any(%s) and contas && %s::bigint[]",
                          (body.item_ids, list(u.contas)))
            ok, fora = [], []
            for it in itens:
                if alvo and not set(it["contas"]) & set(alvo["contas"]):
                    fora.append(it["id"])
                else:
                    ok.append(it["id"])
            if ok:
                conn.execute("""update itens set responsavel_id = %s, distribuido_em = now(), distribuido_por = %s, atualizado_em = now()
                                where id = any(%s)""", (body.user_id, u.id, ok))
                auditar(conn, origem=origem(u), entidade="fila", acao="alterar", user_id=u.id,
                        depois={"distribuiu": len(ok), "para": alvo["nome"] if alvo else None, "item_ids": ok[:200]})
        return {"distribuidos": len(ok), "sem_acesso_a_filial": fora,
                "ignorados": len(body.item_ids) - len(ok) - len(fora)}

    @r.post("/fila/distribuir-automatico")
    def automatico(body: DistribuirAuto, u: UsuarioOS = Depends(exigir("fila.distribuir"))):
        if not body.user_ids:
            raise HTTPException(status_code=400, detail="Escolha ao menos uma pessoa.")
        if body.conta and body.conta not in u.contas:
            raise HTTPException(status_code=403, detail="Conta nao liberada para voce.")
        with db.conexao() as conn:
            equipe = {p["user_id"]: p for p in _equipe(conn)}
            pessoas = [equipe[x] for x in dict.fromkeys(body.user_ids) if x in equipe]
            if not pessoas:
                raise HTTPException(status_code=404, detail="Nenhuma das pessoas escolhidas esta ativa.")
            d = hoje(conn)
            if body.manter_no_dia:
                conn.execute("delete from distribuicao_equipe_dia where dia = %s", (d,))
                for p in pessoas:
                    conn.execute("insert into distribuicao_equipe_dia (dia, user_id, definido_por) values (%s, %s, %s)", (d, p["user_id"], u.id))
            res = distribuir_por_marca(conn, pessoas, d, por=u.id, contas_visiveis=list(u.contas), conta=body.conta,
                                       aba=body.aba, redistribuir=body.redistribuir)
            auditar(conn, origem=origem(u), entidade="fila", acao="alterar", user_id=u.id,
                    depois={"distribuicao_automatica": res["por_pessoa"], "conta": body.conta, "aba": body.aba,
                            "redistribuir": body.redistribuir, "equipe_do_dia": body.manter_no_dia})
        return res

    @r.get("/fila/equipe-do-dia")
    def equipe_do_dia(u: UsuarioOS = Depends(exigir("fila.ver"))):
        with db.conexao() as conn:
            d = hoje(conn)
            equipe = {p["user_id"]: p for p in _equipe(conn)}
            ativos = [r["user_id"] for r in lista(conn, "select user_id::text user_id from distribuicao_equipe_dia where dia = %s", (d,))]
            grupos = lista(conn, """select grupo, user_id::text user_id, itens from distribuicao_grupo_dia
                                    where dia = %s order by itens desc, grupo""", (d,))
        carga = {}
        for g in grupos:
            carga[g["user_id"]] = carga.get(g["user_id"], 0) + g["itens"]
        return {"dia": d.isoformat(), "ativa": bool(ativos),
                "pessoas": [{"user_id": x, "nome": equipe.get(x, {}).get("nome", "?"), "itens_hoje": carga.get(x, 0),
                             **({"nome_real": equipe.get(x, {}).get("nome_real")} if ve_nome_real(u) else {}),
                             "marcas": [nome_grupo(g["grupo"]) for g in grupos if g["user_id"] == x]} for x in ativos]}

    @r.delete("/fila/equipe-do-dia")
    def parar(u: UsuarioOS = Depends(exigir("fila.distribuir"))):
        with db.conexao() as conn:
            d = hoje(conn)
            conn.execute("delete from distribuicao_equipe_dia where dia = %s", (d,))
            auditar(conn, origem=origem(u), entidade="fila", acao="alterar", user_id=u.id, depois={"equipe_do_dia": "parada"})
        return {"ativa": False}

    return r
