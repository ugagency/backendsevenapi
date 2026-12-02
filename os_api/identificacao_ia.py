"""Identificacao com apoio de IA (proposta, etapa 1).

1. Extracao: para produto em 'conferir', a IA le a descricao da Vale e devolve fabricante, referencia, tipo e
   especificacao. Com referencia (conferida no texto) ou especificacao completa, o produto vira 'provavel'
   (metodo 'ia') e sai da conferencia; a pessoa confirma depois, se quiser.
2. Sugestao: o que continua em 'conferir' ganha uma sugestao pronta de produto ja cadastrado que pode ser a mesma
   peca. A juncao so acontece quando uma pessoa confirma.
Roda sozinho (pg_cron chama /os/tarefas/ia) e tambem cobre o passivo. Nenhum preco vai para o modelo."""
import hmac
import os
import re
import time
import unicodedata

from fastapi import APIRouter, Depends, Header, HTTPException
from psycopg.types.json import Jsonb

from . import db, ia
from .acesso import UsuarioOS, exigir
from .comum import lista, um

SISTEMA_EXTRACAO = (
    "Voce le descricoes de itens de compra da Vale (pecas e materiais industriais) e extrai a identidade da peca. "
    "Responda somente com JSON, sem texto fora dele: "
    '{"classe":"referencia|especificacao|insuficiente","fabricante":"","referencia":"","tipo":"","especificacao":"",'
    '"termos_busca":[],"motivo":""}. '
    "classe referencia: o texto traz o codigo do fabricante (part number, modelo) de uma peca especifica; preencha "
    "fabricante (a marca) e referencia exatamente como aparecem no texto. "
    "classe especificacao: item padronizado, sem marca obrigatoria, em que o texto traz o tipo e as caracteristicas que "
    "definem a compra (medidas principais, material ou norma, classe de pressao, tensao, corrente etc.), de modo que dois "
    "fornecedores cotariam a mesma coisa. Exemplos: parafuso sextavado M12x50 aco inox A2 DIN 933; flange sobreposto aco "
    "carbono ASTM A181 1 1/2 pol 150 lb face com ressalto; chapa inox AISI 304 360 x 1000 x 0,3 mm; elo fusivel tipo K 50 A. "
    "Texto longo de especificacao tecnica tambem conta, se definir o item. "
    "classe insuficiente: falta informacao para saber exatamente qual peca e (ex.: perfil de aco sem formato nem medida, "
    "so a classificacao fiscal, 'conforme amostra', so o codigo do desenho sem dizer o que e). "
    "tipo = nome curto do item em portugues. especificacao = medidas e caracteristicas principais em uma linha. "
    "termos_busca = ate 6 palavras ou codigos para achar a mesma peca num cadastro, com abreviacoes expandidas "
    "(ex.: ROL vira ROLAMENTO). Nunca invente fabricante ou referencia que nao estejam escritos no texto.")

SISTEMA_CONFERENCIA = (
    "Voce ajuda a identificar pecas industriais. Recebe a descricao de um item novo e uma lista de produtos ja "
    "cadastrados. Diga se o item novo e a MESMA peca de algum produto da lista (mesmo fabricante e mesma referencia, ou "
    "descricao tecnica equivalente). Pecas parecidas mas de medida, modelo ou fabricante diferente NAO sao a mesma. "
    "Responda somente com JSON: "
    '{"produto_id": <id da lista ou null>, "confianca": "alta|media|baixa", "motivo": "uma ou duas frases"}. '
    "Na duvida, produto_id null.")

CLASSES = ("referencia", "especificacao", "insuficiente")
IGNORAR = {"DE", "DA", "DO", "DAS", "DOS", "PARA", "COM", "SEM", "E", "EM", "TIPO", "MODELO", "REF", "UN", "PC", "PCS",
           "ITEM", "PECA", "MATERIAL", "CONFORME", "DESENHO"}


def _alnum(s: str) -> str:
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode().upper()
    return re.sub(r"[^A-Z0-9]", "", s)


def _palavras(texto: str, n=6):
    t = unicodedata.normalize("NFKD", texto or "").encode("ascii", "ignore").decode().upper()
    vistos = []
    for w in re.sub(r"[^A-Z0-9 ]+", " ", t).split():
        if len(w) >= 3 and w not in IGNORAR and w not in vistos:
            vistos.append(w)
    return vistos[:n]


def ref_chave(fab: str, ref: str) -> str:
    """Mesma regra da cascata em SQL (005): fabricante com espacos simples | referencia sem espaco, hifen, ponto e barra."""
    return re.sub(r"\s+", " ", fab.strip().upper()) + "|" + re.sub(r"[\s\-./]", "", ref.strip().upper())


def validar_extracao(d: dict, texto: str) -> dict:
    """Confere a resposta contra o texto original: fabricante e referencia que nao estao escritos sao descartados."""
    base = _alnum(texto)
    classe = d.get("classe") if d.get("classe") in CLASSES else "insuficiente"
    fab = str(d.get("fabricante") or "").strip()[:80]
    ref = str(d.get("referencia") or "").strip()[:80]
    if fab and _alnum(fab) not in base:
        fab = ""
    if ref and (len(_alnum(ref)) < 3 or not re.search(r"\d", ref) or _alnum(ref) not in base):
        ref = ""
    esp = str(d.get("especificacao") or "").strip()[:300]
    if classe == "referencia" and not ref:
        classe = "especificacao" if esp else "insuficiente"
    if classe == "especificacao" and not esp:
        classe = "insuficiente"
    termos = [str(t).strip()[:40] for t in (d.get("termos_busca") or []) if str(t).strip()][:6]
    return {"classe": classe, "fabricante": fab or None, "referencia": ref or None, "tipo": str(d.get("tipo") or "").strip()[:80] or None,
            "especificacao": esp or None, "termos_busca": termos, "motivo": str(d.get("motivo") or "").strip()[:300] or None}


def candidatos(conn, p: dict, termos=()):
    palavras = []
    for t in list(termos) + _palavras(p["nome"]) + _palavras(p.get("descricao") or "", 4):
        for w in _palavras(t, 3):
            if w not in palavras:
                palavras.append(w)
    palavras = palavras[:8]
    conds, par = [], []
    for w in palavras:
        conds.append("(upper(q.nome) like %s or upper(coalesce(q.descricao, '')) like %s)"); par += [f"%{w}%", f"%{w}%"]
    if p.get("fabricante"):
        conds.append("upper(q.fabricante) = upper(%s)"); par.append(p["fabricante"])
    if p.get("referencia"):
        conds.append("upper(q.referencia) = upper(%s)"); par.append(p["referencia"])
    if not conds:
        return []
    soma = " + ".join(f"(case when {c} then 1 else 0 end)" for c in conds)
    return lista(conn, f"""select q.id, q.nome, q.fabricante, q.referencia, left(q.descricao, 400) descricao,
            (select array_agg(codigo order by codigo) from produto_codigos pc where pc.produto_id = q.id) codigos,
            ({soma}) pontos
            from produtos q where q.id <> %s and q.juntado_em is null and q.nivel in ('certeza', 'provavel')
              and ({' or '.join(conds)})
            order by pontos desc, (q.nivel = 'certeza') desc, q.id limit 15""", par + [p["id"]] + par)


def sugerir(conn, p: dict, termos=(), origem="botao", por=None, timeout=None) -> dict:
    """Pede a IA o produto cadastrado que e a mesma peca. Grava a sugestao. Levanta ia.IAIndisponivel."""
    cand = candidatos(conn, p, termos)
    if not cand:
        conn.execute("""insert into sugestoes_ia_produto (produto_id, candidato_id, confianca, motivo, candidatos, pedida_por, origem)
                        values (%s, null, null, %s, 0, %s, %s)""", (p["id"], "Nenhum produto parecido no cadastro.", por, origem))
        return {"sugestao": None, "motivo": "Nenhum produto cadastrado parecido com este para comparar.", "comparados": 0}
    txt = [f"ITEM NOVO: {p['nome']}", f"Fabricante: {p.get('fabricante') or '-'} | Referencia: {p.get('referencia') or '-'}",
           f"Descricao: {(p.get('descricao') or '-')[:700]}", "", "PRODUTOS CADASTRADOS:"]
    for c in cand:
        txt.append(f"id {c['id']}: {c['nome']} | fabricante {c['fabricante'] or '-'} | referencia {c['referencia'] or '-'} | "
                   f"{(c['descricao'] or '')[:300]}")
    resp = ia.chamar(SISTEMA_CONFERENCIA, "\n".join(txt), timeout=timeout)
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
    conn.execute("""insert into sugestoes_ia_produto (produto_id, candidato_id, confianca, motivo, candidatos, pedida_por, origem)
                    values (%s, %s, %s, %s, %s, %s, %s)""", (p["id"], escolhido, confianca, motivo, len(cand), por, origem))
    if not escolhido:
        return {"sugestao": None, "motivo": motivo or "A IA nao encontrou um produto cadastrado que seja a mesma peca.",
                "comparados": len(cand)}
    c = ids[escolhido]
    return {"sugestao": {k: c[k] for k in ("id", "nome", "fabricante", "referencia", "codigos")},
            "confianca": confianca, "motivo": motivo, "comparados": len(cand)}


def processar_produto(pid: int, timeout=20) -> str:
    """Extrai, aplica e, se continuar em conferencia, deixa a sugestao pronta. Devolve a classe."""
    with db.conexao() as conn:
        p = um(conn, "select id, nome, descricao, fabricante, referencia, nivel, metodo from produtos where id = %s", (pid,))
        descs = [r["descricao"] for r in lista(conn, """select distinct l.descricao from linha_produto lp join linhas_evento l on l.id = lp.linha_id
                                                         where lp.produto_id = %s and l.descricao is not null limit 3""", (pid,))]
    textos = [t for t in dict.fromkeys([p["descricao"] or ""] + descs) if t.strip()]
    texto = "\n---\n".join(t[:800] for t in textos) or p["nome"]
    resp = ia.chamar(SISTEMA_EXTRACAO, f"Nome no cadastro: {p['nome']}\nDescricao(oes) da Vale:\n{texto}", timeout=timeout)
    bruto = ia.extrair_json(resp["texto"])
    if bruto is None:
        with db.conexao() as conn:
            conn.execute("update produtos set ia_extracao = %s where id = %s", (Jsonb({"erro": "resposta invalida da IA"}), pid))
        return "erro"
    ex = validar_extracao(bruto, texto)
    with db.conexao() as conn:
        if ex["classe"] in ("referencia", "especificacao"):
            chave = ref_chave(ex["fabricante"], ex["referencia"]) if ex["fabricante"] and ex["referencia"] else None
            n = conn.execute("""update produtos set nivel = 'provavel', metodo = 'ia', fabricante = coalesce(fabricante, %s),
                                referencia = coalesce(referencia, %s), ref_chave = coalesce(ref_chave, %s), ia_extracao = %s
                                where id = %s and nivel = 'conferir' and metodo <> 'pessoa' and juntado_em is null""",
                             (ex["fabricante"].upper() if ex["fabricante"] else None, ex["referencia"], chave, Jsonb(ex), pid)).rowcount
            if n:
                conn.execute("select atualizar_abas(%s)", ([pid],))
            return ex["classe"]
        conn.execute("update produtos set ia_extracao = %s where id = %s", (Jsonb(ex), pid))
        p2 = dict(p) | {"fabricante": p["fabricante"] or ex["fabricante"], "referencia": p["referencia"] or ex["referencia"]}
        sugerir(conn, p2, ex["termos_busca"], origem="auto", timeout=timeout)
    return "insuficiente"


def processar_lote(limite=6, tempo_max=40.0) -> dict:
    inicio = time.monotonic()
    with db.conexao() as conn:
        # reserva o lote (marca a hora) para duas rodadas nao pegarem o mesmo produto
        ids = [r["id"] for r in lista(conn, """
            update produtos set ia_processado_em = now() where id in (
              select p.id from produtos p
              left join lateral (select min(i.prazo) pz from itens i where i.produto_id = p.id
                                 and i.andamento in ('a_cotar', 'em_cotacao') and (i.prazo is null or i.prazo >= current_date)) a on true
              where p.nivel = 'conferir' and p.ia_processado_em is null and p.juntado_em is null
              order by a.pz nulls last, p.id limit %s for update of p skip locked)
            returning id""", (limite,))]
    feitos = {"referencia": 0, "especificacao": 0, "insuficiente": 0, "erro": 0}
    pendentes = list(ids)
    erro = None
    for pid in ids:
        if time.monotonic() - inicio > tempo_max:
            break
        try:
            feitos[processar_produto(pid)] += 1
            pendentes.remove(pid)
        except ia.IAIndisponivel as e:
            erro = str(e)
            break
    if pendentes:  # nao deu tempo ou a IA caiu: devolve para a proxima rodada
        with db.conexao() as conn:
            conn.execute("update produtos set ia_processado_em = null where id = any(%s)", (pendentes,))
    return {"processados": sum(feitos.values()), **feitos, "devolvidos": len(pendentes), "erro": erro}


def status(conn) -> dict:
    r = um(conn, """select
        count(*) filter (where nivel = 'conferir' and ia_processado_em is null and juntado_em is null) pendentes,
        count(*) filter (where ia_processado_em is not null) processados,
        count(*) filter (where metodo = 'ia' and nivel = 'provavel' and juntado_em is null) identificados_pela_ia,
        count(*) filter (where nivel = 'conferir' and juntado_em is null) ainda_em_conferencia
        from produtos""")
    r["sugestoes_prontas"] = um(conn, """select count(distinct s.produto_id) n from sugestoes_ia_produto s join produtos p on p.id = s.produto_id
                                        where s.candidato_id is not null and p.nivel = 'conferir' and p.juntado_em is null""")["n"]
    return r


def rotas_tarefas_ia() -> APIRouter:
    """Chamada pelo pg_cron do Supabase, sem login de usuario: protegida pelo token OS_TAREFAS_TOKEN."""
    r = APIRouter(prefix="/os")

    @r.post("/tarefas/ia")
    def tarefa(x_tarefa_token: str = Header(default="")):
        esperado = os.getenv("OS_TAREFAS_TOKEN", "")
        if not esperado or not hmac.compare_digest(x_tarefa_token, esperado):
            raise HTTPException(status_code=401, detail="Token invalido.")
        if not ia.configurada():
            return {"processados": 0, "erro": "IA nao configurada"}
        return processar_lote()

    return r


def rotas_ia_admin() -> APIRouter:
    r = APIRouter(prefix="/os")

    @r.get("/admin/ia/status")
    def ver_status(u: UsuarioOS = Depends(exigir("identificacao.resolver"))):
        with db.conexao() as conn:
            return status(conn) | {"ia_configurada": ia.configurada()}

    @r.post("/admin/ia/processar")
    def processar_agora(u: UsuarioOS = Depends(exigir("identificacao.resolver"))):
        if not ia.configurada():
            raise HTTPException(status_code=503, detail="A IA nao esta configurada neste ambiente (falta OS_OPENROUTER_KEY).")
        return processar_lote()

    return r
