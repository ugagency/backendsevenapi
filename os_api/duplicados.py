"""Possiveis duplicados: codigos Vale diferentes com a mesma descricao completa ou a mesma referencia de fabricante.
Nao juntam sozinhos (medida ou modelo podem ser diferentes): a IA da um parecer e a pessoa decide na Conferencia.
Tambem lista as juncoes automaticas (codigo x sem codigo), cada uma com desfazer."""
from concurrent.futures import ThreadPoolExecutor
from typing import Optional

import psycopg
from fastapi import APIRouter, Depends, HTTPException, Query
from pydantic import BaseModel

from . import db, ia
from .acesso import UsuarioOS, exigir
from .auditoria import auditar
from .comum import lista, origem, um

GRUPOS_SQL = """
with d as (
  select p.id, desc_norm(p.descricao) dn, p.ref_chave from produtos p
  where p.juntado_em is null and p.assinatura like 'V|%' and p.nivel <> 'nao_identificavel'),
g as (
  select md5('D|' || dn) chave, 'mesma descrição' tipo, array_agg(id order by id) ids from d where length(dn) >= 30 group by dn having count(*) > 1
  union all
  select md5('R|' || ref_chave), 'mesma referência', array_agg(id order by id) from d where ref_chave is not null group by ref_chave having count(*) > 1)
select distinct on (g.chave) g.chave, g.tipo, g.ids, r.veredito, r.ia_em from g left join duplicados_revisao r on r.chave = g.chave
where r.decisao is null order by g.chave"""

SISTEMA = (
    "Voce compara cadastros de materiais industriais da Vale. Recebe dois ou mais cadastros com codigos diferentes. "
    "Diga se TODOS descrevem exatamente a mesma peca fisica: mesmo fabricante, mesma referencia e mesmas medidas. "
    "Diferenca de medida, bitola, tensao, material, comprimento ou modelo = pecas diferentes. "
    'Responda somente com JSON: {"mesma_peca": true|false, "confianca": "alta|media|baixa", "motivo": "uma frase"}. '
    "Na duvida, mesma_peca false.")


class Juntar(BaseModel):
    destino_id: int


def _grupos(conn) -> list:
    gs = lista(conn, GRUPOS_SQL)
    ids = sorted({i for g in gs for i in g["ids"]})
    prods = {p["id"]: p for p in lista(conn, """
        select p.id, p.nome, left(p.descricao, 600) descricao, p.fabricante, p.referencia,
               (select array_agg(codigo order by codigo) from produto_codigos pc where pc.produto_id = p.id) codigos,
               (select count(*) from itens i where i.produto_id = p.id) ocorrencias,
               (select max(h.preco_compra) filter (where h.preco_compra > 0) from historico_importado h where h.produto_id = p.id) ultimo_preco_planilha
        from produtos p where p.id = any(%s)""", (ids,))} if ids else {}
    for g in gs:
        g["produtos"] = [prods[i] for i in g["ids"] if i in prods]
    return [g for g in gs if len(g["produtos"]) > 1]


def rotas_duplicados() -> APIRouter:
    r = APIRouter(prefix="/os")

    @r.get("/conferencia/duplicados")
    def listar(u: UsuarioOS = Depends(exigir("fila.ver"))):
        with db.conexao() as conn:
            gs = _grupos(conn)
            auto = um(conn, "select count(*) n from produto_juncoes where motivo like 'automatico:%' and desfeito_em is null")["n"]
        # os que a IA acha que sao a mesma peca primeiro
        ordem = {True: 0, None: 1, False: 2}
        gs.sort(key=lambda g: ordem.get((g["veredito"] or {}).get("mesma_peca"), 1))
        return {"grupos": gs, "juncoes_automaticas": auto, "ia": ia.configurada()}

    @r.post("/conferencia/duplicados/ia")
    def pedir_ia(limite: int = Query(10, ge=1, le=15), u: UsuarioOS = Depends(exigir("identificacao.resolver"))):
        """Pede o parecer da IA para ate `limite` grupos de uma vez, em paralelo (cabe no tempo da Vercel).
        A tela chama de novo ate `restantes` chegar a zero."""
        if not ia.configurada():
            raise HTTPException(status_code=503, detail="IA nao configurada (OS_OPENROUTER_KEY).")
        with db.conexao() as conn:
            pend = [g for g in _grupos(conn) if not g["veredito"]][:limite]

        def parecer(g):
            txt = "\n\n".join(f"Cadastro {k + 1} (codigos {', '.join(p['codigos'] or [])}): {p['descricao']}" for k, p in enumerate(g["produtos"]))
            try:
                v = ia.extrair_json(ia.chamar(SISTEMA, txt, timeout=35)["texto"]) or {}
            except Exception:  # um grupo que falha fica para a proxima rodada
                return g["chave"], None
            return g["chave"], {"mesma_peca": bool(v.get("mesma_peca")), "confianca": str(v.get("confianca") or "baixa"),
                                "motivo": str(v.get("motivo") or "")[:400]}

        with ThreadPoolExecutor(max_workers=8) as ex:
            res = list(ex.map(parecer, pend))
        feitos = 0
        with db.conexao() as conn:
            for chave, ver in res:
                if ver is None:
                    continue
                conn.execute("""insert into duplicados_revisao (chave, veredito, ia_em) values (%s, %s, now())
                                on conflict (chave) do update set veredito = excluded.veredito, ia_em = now()""",
                             (chave, psycopg.types.json.Jsonb(ver)))
                feitos += 1
            restantes = sum(1 for g in _grupos(conn) if not g["veredito"])
        if pend and not feitos:
            raise HTTPException(status_code=503, detail="A IA nao respondeu agora. Tente de novo em instantes.")
        return {"processados": feitos, "restantes": restantes}

    @r.post("/conferencia/duplicados/{chave}/juntar")
    def juntar(chave: str, body: Juntar, u: UsuarioOS = Depends(exigir("identificacao.resolver"))):
        with db.conexao() as conn:
            g = next((x for x in _grupos(conn) if x["chave"] == chave), None)
            if not g or body.destino_id not in g["ids"]:
                raise HTTPException(status_code=404, detail="Grupo nao encontrado ou ja resolvido.")
            juncoes = []
            for pid in g["ids"]:
                if pid != body.destino_id:
                    try:
                        juncoes.append(conn.execute("select juntar_produto(%s, %s, %s, %s)",
                                                    (pid, body.destino_id, u.id, f"duplicado: {g['tipo']}")).fetchone()[0])
                    except psycopg.errors.RaiseException as e:
                        raise HTTPException(status_code=400, detail=str(e).splitlines()[0])
            conn.execute("""insert into duplicados_revisao (chave, decisao, decidido_por, decidido_em) values (%s, 'juntado', %s, now())
                            on conflict (chave) do update set decisao = 'juntado', decidido_por = excluded.decidido_por, decidido_em = now()""",
                         (chave, u.id))
            auditar(conn, origem=origem(u), entidade="produto", entidade_id=body.destino_id, acao="alterar", user_id=u.id,
                    depois={"juntou": [i for i in g["ids"] if i != body.destino_id], "juncoes": juncoes, "tipo": g["tipo"]})
        return {"juncoes": juncoes}

    @r.post("/conferencia/duplicados/{chave}/diferentes")
    def diferentes(chave: str, u: UsuarioOS = Depends(exigir("identificacao.resolver"))):
        with db.conexao() as conn:
            conn.execute("""insert into duplicados_revisao (chave, decisao, decidido_por, decidido_em) values (%s, 'diferentes', %s, now())
                            on conflict (chave) do update set decisao = 'diferentes', decidido_por = excluded.decidido_por, decidido_em = now()""",
                         (chave, u.id))
            auditar(conn, origem=origem(u), entidade="produto", entidade_id=None, acao="alterar", user_id=u.id,
                    depois={"duplicado_descartado": chave})
        return {"ok": True}

    @r.get("/conferencia/juncoes-automaticas")
    def automaticas(pagina: int = Query(1, ge=1), u: UsuarioOS = Depends(exigir("fila.ver"))):
        with db.conexao() as conn:
            total = um(conn, "select count(*) n from produto_juncoes where motivo like 'automatico:%' and desfeito_em is null")["n"]
            rows = lista(conn, """
                select j.id, j.motivo, j.em feita_em, o.id origem_id, left(o.descricao, 300) origem_descricao, o.assinatura origem_assinatura,
                       d.id destino_id, d.nome destino_nome,
                       (select array_agg(codigo order by codigo) from produto_codigos pc where pc.produto_id = d.id) destino_codigos,
                       cardinality(j.linhas) linhas, cardinality(j.historico) historico
                from produto_juncoes j join produtos o on o.id = j.origem_id join produtos d on d.id = j.destino_id
                where j.motivo like 'automatico:%%' and j.desfeito_em is null order by j.id desc limit 30 offset %s""", ((pagina - 1) * 30,))
        return {"total": total, "pagina": pagina, "juncoes": rows}

    return r
