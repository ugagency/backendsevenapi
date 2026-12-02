"""Busca de provavel fornecedor na internet (botao na ficha) e sugestao da IA na conferencia.
Nenhum preco entra no que vai para o modelo: so nome, fabricante, referencia, descricao e UF."""
import re
import unicodedata
from datetime import datetime, timedelta, timezone
from typing import Optional

from fastapi import APIRouter, Depends, HTTPException
from pydantic import BaseModel

from . import db, ia
from .acesso import UsuarioOS, exigir
from .auditoria import auditar
from .comum import lista, origem, um

UFS = {"AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA", "MT", "MS", "MG", "PA", "PB", "PR", "PE", "PI", "RJ",
       "RN", "RS", "RO", "RR", "SC", "SP", "SE", "TO"}

SISTEMA_BUSCA = (
    "Voce ajuda uma distribuidora industrial brasileira a encontrar onde comprar uma peca no Brasil. Use a busca na web. "
    "Procure empresas que vendem, distribuem ou representam esta peca ou a marca no Brasil: distribuidor autorizado, "
    "revenda, representante comercial ou o proprio fabricante. Prefira empresas na UF de entrega ou perto dela. "
    "Responda somente com JSON, sem texto fora dele, neste formato: "
    '{"fornecedores":[{"nome":"","site":"","cidade":"","uf":"","telefone":"","email":"","fonte":"","motivo":""}]} '
    "com no maximo 6 empresas. fonte = endereco da pagina onde voce encontrou a empresa. motivo = uma frase curta dizendo "
    "por que ela serve (ex.: distribuidor autorizado da marca em MG). Nao invente nada: telefone, e-mail ou cidade que "
    "voce nao viu numa pagina ficam vazios. Se nao encontrar nenhuma empresa, devolva a lista vazia.")

SISTEMA_CONFERENCIA = (
    "Voce ajuda a identificar pecas industriais. Recebe a descricao de um item novo e uma lista numerada de produtos ja "
    "cadastrados. Diga se o item novo e a MESMA peca de algum produto da lista (mesmo fabricante e mesma referencia, ou "
    "descricao tecnica equivalente). Pecas parecidas mas de medida, modelo ou fabricante diferente NAO sao a mesma. "
    "Responda somente com JSON: "
    '{"produto_id": <id da lista ou null>, "confianca": "alta|media|baixa", "motivo": "uma ou duas frases"}. '
    "Na duvida, produto_id null.")

VALIDA_TEMPO = timedelta(minutes=10)


def _norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode().upper()
    return re.sub(r"[^A-Z0-9 ]+", " ", s)


def _url(x) -> Optional[str]:
    x = (x or "").strip()
    return x if re.match(r"^https?://", x, re.I) else None


def _palavras(nome: str):
    ignorar = {"DE", "DA", "DO", "PARA", "COM", "E", "EM", "TIPO", "MODELO", "REF", "UN", "PC"}
    return [w for w in _norm(nome).split() if len(w) >= 3 and w not in ignorar][:5]


class Descarte(BaseModel):
    motivo: Optional[str] = None


def rotas_buscas() -> APIRouter:
    r = APIRouter(prefix="/os")

    @r.post("/produtos/{pid}/buscar-fornecedores")
    def buscar_fornecedores(pid: int, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        with db.conexao() as conn:
            p = um(conn, "select id, nome, descricao, fabricante, referencia from produtos where id = %s", (pid,))
            if not p:
                raise HTTPException(status_code=404, detail="Produto nao encontrado.")
            recente = um(conn, "select max(buscada_em) em from sugestoes_web where produto_id = %s", (pid,))["em"]
            if recente and datetime.now(timezone.utc) - recente < VALIDA_TEMPO:
                raise HTTPException(status_code=429, detail="Este produto foi pesquisado ha poucos minutos. Veja as sugestoes abaixo.")
            uf = um(conn, """select uf from itens where produto_id = %s and uf is not null
                             order by capturado_em desc nulls last limit 1""", (pid,))
        partes = [f"Peca: {p['nome']}"]
        if p["fabricante"]:
            partes.append(f"Fabricante: {p['fabricante']}")
        if p["referencia"]:
            partes.append(f"Referencia: {p['referencia']}")
        if p["descricao"]:
            partes.append(f"Descricao: {p['descricao'][:700]}")
        partes.append(f"UF de entrega: {uf['uf'] if uf else 'nao informada'}")
        try:
            resp = ia.chamar(SISTEMA_BUSCA, "\n".join(partes), web=True)
        except ia.IAIndisponivel as e:
            raise HTTPException(status_code=503, detail=str(e))
        dados = ia.extrair_json(resp["texto"]) or {}
        fontes = [f["url"] for f in resp["fontes"]]
        achados = []
        for c in (dados.get("fornecedores") or [])[:6]:
            if not isinstance(c, dict) or not str(c.get("nome") or "").strip():
                continue
            uf_c = str(c.get("uf") or "").strip().upper()
            achados.append({"nome": str(c["nome"]).strip()[:120], "site": _url(c.get("site")),
                            "cidade": str(c.get("cidade") or "").strip()[:80] or None, "uf": uf_c if uf_c in UFS else None,
                            "telefone": str(c.get("telefone") or "").strip()[:40] or None,
                            "email": (str(c.get("email") or "").strip()[:120] or None) if "@" in str(c.get("email") or "") else None,
                            "fonte_url": _url(c.get("fonte")) or _url(c.get("site")) or (fontes[0] if fontes else None),
                            "motivo": str(c.get("motivo") or "").strip()[:240] or None})
        with db.conexao() as conn:
            # a busca nova substitui as sugestoes ainda abertas deste produto
            conn.execute("update sugestoes_web set situacao = 'descartada', decidida_por = %s, decidida_em = now() "
                         "where produto_id = %s and situacao = 'aberta'", (u.id, pid))
            for a in achados:
                f = um(conn, """select f.id from fornecedores f where upper(f.nome) = upper(%s)
                                or exists (select 1 from fornecedor_nomes n where n.fornecedor_id = f.id and upper(n.nome) = upper(%s))
                                limit 1""", (a["nome"], a["nome"]))
                conn.execute("""insert into sugestoes_web (produto_id, nome, site, cidade, uf, telefone, email, fonte_url, motivo,
                                fornecedor_id, buscada_por) values (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)""",
                             (pid, a["nome"], a["site"], a["cidade"], a["uf"], a["telefone"], a["email"], a["fonte_url"],
                              a["motivo"], f["id"] if f else None, u.id))
            auditar(conn, origem=origem(u), entidade="produto", entidade_id=pid, acao="alterar", user_id=u.id,
                    depois={"busca_fornecedor_web": len(achados)})
            abertas = sugestoes_web_abertas(conn, pid)
        return {"encontrados": len(achados), "sugestoes_web": abertas}

    @r.post("/sugestoes-web/{sid}/confirmar")
    def confirmar(sid: int, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        with db.conexao() as conn:
            s = um(conn, "select * from sugestoes_web where id = %s for update", (sid,))
            if not s or s["situacao"] != "aberta":
                raise HTTPException(status_code=404, detail="Sugestao nao encontrada ou ja decidida.")
            fid = s["fornecedor_id"]
            if not fid:
                igual = um(conn, """select f.id from fornecedores f where upper(f.nome) = upper(%s)
                                    or exists (select 1 from fornecedor_nomes n where n.fornecedor_id = f.id and upper(n.nome) = upper(%s))
                                    limit 1""", (s["nome"], s["nome"]))
                if igual:
                    fid = igual["id"]
                else:
                    obs = "Encontrado na busca na internet" + (f": {s['fonte_url']}" if s["fonte_url"] else "") + \
                          (f" · site {s['site']}" if s["site"] else "")
                    fid = conn.execute("""insert into fornecedores (nome, cidade, uf, telefone, email, observacao)
                                          values (%s, %s, %s, %s, %s, %s) returning id""",
                                       (s["nome"], s["cidade"], s["uf"], s["telefone"], s["email"], obs)).fetchone()[0]
                    auditar(conn, origem=origem(u), entidade="fornecedor", entidade_id=fid, acao="criar", user_id=u.id,
                            depois={"nome": s["nome"], "origem": "busca_web", "sugestao_id": sid})
            conn.execute("""insert into produto_fornecedores (produto_id, fornecedor_id, origem, confirmado_por)
                            values (%s, %s, 'busca', %s) on conflict do nothing""", (s["produto_id"], fid, u.id))
            conn.execute("update sugestoes_web set situacao = 'confirmada', fornecedor_id = %s, decidida_por = %s, decidida_em = now() "
                         "where id = %s", (fid, u.id, sid))
            conn.execute("select atualizar_abas(%s)", ([s["produto_id"]],))
            auditar(conn, origem=origem(u), entidade="produto", entidade_id=s["produto_id"], acao="alterar",
                    user_id=u.id, depois={"vinculou_fornecedor": fid, "origem": "busca"})
        return {"fornecedor_id": fid}

    @r.post("/sugestoes-web/{sid}/descartar")
    def descartar(sid: int, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        with db.conexao() as conn:
            n = conn.execute("update sugestoes_web set situacao = 'descartada', decidida_por = %s, decidida_em = now() "
                             "where id = %s and situacao = 'aberta'", (u.id, sid)).rowcount
        if not n:
            raise HTTPException(status_code=404, detail="Sugestao nao encontrada ou ja decidida.")
        return {"ok": True}

    @r.post("/conferencia/{pid}/sugestao-ia")
    def sugestao_ia(pid: int, u: UsuarioOS = Depends(exigir("identificacao.resolver"))):
        with db.conexao() as conn:
            p = um(conn, """select p.id, p.nome, p.descricao, p.fabricante, p.referencia,
                            (select array_agg(codigo order by codigo) from produto_codigos pc where pc.produto_id = p.id) codigos
                            from produtos p where p.id = %s and p.juntado_em is null""", (pid,))
            if not p:
                raise HTTPException(status_code=404, detail="Produto nao encontrado.")
            palavras = _palavras(p["nome"]) or _palavras(p["descricao"] or "")
            conds, par = [], []
            for w in palavras:
                conds.append("upper(q.nome) like %s"); par.append(f"%{w}%")
            if p["fabricante"]:
                conds.append("upper(q.fabricante) = upper(%s)"); par.append(p["fabricante"])
            if p["referencia"]:
                conds.append("upper(q.referencia) = upper(%s)"); par.append(p["referencia"])
            if not conds:
                return {"sugestao": None, "motivo": "A descricao deste item nao tem palavras suficientes para comparar."}
            soma = " + ".join(f"(case when {c} then 1 else 0 end)" for c in conds)
            cand = lista(conn, f"""select q.id, q.nome, q.fabricante, q.referencia, left(q.descricao, 400) descricao,
                    (select array_agg(codigo order by codigo) from produto_codigos pc where pc.produto_id = q.id) codigos,
                    ({soma}) pontos
                    from produtos q where q.id <> %s and q.juntado_em is null and q.nivel <> 'nao_identificavel'
                      and ({' or '.join(conds)})
                    order by pontos desc, (q.nivel = 'certeza') desc, q.id limit 15""", par + [pid] + par)
        if not cand:
            return {"sugestao": None, "motivo": "Nenhum produto cadastrado parecido com este para comparar."}
        txt = [f"ITEM NOVO: {p['nome']}", f"Fabricante: {p['fabricante'] or '-'} | Referencia: {p['referencia'] or '-'}",
               f"Descricao: {(p['descricao'] or '-')[:700]}", "", "PRODUTOS CADASTRADOS:"]
        for c in cand:
            txt.append(f"id {c['id']}: {c['nome']} | fabricante {c['fabricante'] or '-'} | referencia {c['referencia'] or '-'} | "
                       f"{(c['descricao'] or '')[:300]}")
        try:
            resp = ia.chamar(SISTEMA_CONFERENCIA, "\n".join(txt))
        except ia.IAIndisponivel as e:
            raise HTTPException(status_code=503, detail=str(e))
        d = ia.extrair_json(resp["texto"]) or {}
        ids = {c["id"]: c for c in cand}
        try:
            escolhido = int(d.get("produto_id")) if d.get("produto_id") not in (None, "", "null") else None
        except (TypeError, ValueError):
            escolhido = None
        if escolhido not in ids:
            escolhido = None
        confianca = d.get("confianca") if d.get("confianca") in ("alta", "media", "baixa") else "baixa"
        motivo = str(d.get("motivo") or "").strip()[:400] or None
        with db.conexao() as conn:
            conn.execute("""insert into sugestoes_ia_produto (produto_id, candidato_id, confianca, motivo, candidatos, pedida_por)
                            values (%s, %s, %s, %s, %s, %s)""", (pid, escolhido, confianca, motivo, len(cand), u.id))
        if not escolhido:
            return {"sugestao": None, "motivo": motivo or "A IA nao encontrou um produto cadastrado que seja a mesma peca.",
                    "comparados": len(cand)}
        c = ids[escolhido]
        return {"sugestao": {k: c[k] for k in ("id", "nome", "fabricante", "referencia", "codigos")},
                "confianca": confianca, "motivo": motivo, "comparados": len(cand)}

    return r


def sugestoes_web_abertas(conn, pid):
    return lista(conn, """select id, nome, site, cidade, uf, telefone, email, fonte_url, motivo, fornecedor_id, buscada_em
                          from sugestoes_web where produto_id = %s and situacao = 'aberta' order by id""", (pid,))
