"""Divisao dos itens entre cotadores: quem distribui (Administrador, Supervisor) escolhe para quem vai cada item,
na mao ou em rodizio automatico. O responsavel e itens.responsavel_id; quem assume a cotacao tambem vira responsavel."""
from typing import List, Optional

from fastapi import APIRouter, Depends, HTTPException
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


def _equipe(conn):
    return lista(conn, """select u.user_id::text user_id, coalesce(nullif(u.nome, ''), u.email) nome, u.perfil,
                                 coalesce(array_agg(uc.conta_id) filter (where uc.conta_id is not null), '{}') contas
                          from usuarios u left join usuario_contas uc on uc.user_id = u.user_id
                          where u.ativo and u.perfil = any(%s) group by 1, 2, 3 order by 2""", (list(PERFIS_QUE_COTAM),))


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
            cond, par = ["i.contas && %s::bigint[]", "i.andamento = 'a_cotar'", "(i.prazo is null or i.prazo >= current_date)"], [list(u.contas)]
            if not body.redistribuir:
                cond.append("i.responsavel_id is null")
            if body.conta:
                cond.append("%s = any(i.contas)"); par.append(body.conta)
            if body.aba:
                cond.append("i.aba = %s"); par.append(body.aba)
            itens = lista(conn, f"select i.id, i.contas from itens i where {' and '.join(cond)} order by i.prazo nulls last, i.id", par)
            # rodizio: cada item vai para a proxima pessoa que tem acesso a filial dele, equilibrando a quantidade
            carga = {p["user_id"]: 0 for p in pessoas}
            por_pessoa = {p["user_id"]: [] for p in pessoas}
            sem_ninguem = 0
            for it in itens:
                aptos = [p for p in pessoas if set(it["contas"]) & set(p["contas"])]
                if not aptos:
                    sem_ninguem += 1
                    continue
                esc = min(aptos, key=lambda p: carga[p["user_id"]])
                carga[esc["user_id"]] += 1
                por_pessoa[esc["user_id"]].append(it["id"])
            for uid, ids in por_pessoa.items():
                if ids:
                    conn.execute("""update itens set responsavel_id = %s, distribuido_em = now(), distribuido_por = %s, atualizado_em = now()
                                    where id = any(%s)""", (uid, u.id, ids))
            resumo = [{"nome": equipe[uid]["nome"], "itens": len(ids)} for uid, ids in por_pessoa.items()]
            auditar(conn, origem=origem(u), entidade="fila", acao="alterar", user_id=u.id,
                    depois={"distribuicao_automatica": resumo, "conta": body.conta, "aba": body.aba, "redistribuir": body.redistribuir})
        return {"distribuidos": sum(x["itens"] for x in resumo), "por_pessoa": resumo, "sem_pessoa_com_acesso": sem_ninguem}

    return r
