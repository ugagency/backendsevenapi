"""Spec 05: cadastro unico de fornecedores, marcas, vinculo com produto, sugestoes e solicitacao de cotacao."""
import re
from typing import List, Optional

from fastapi import APIRouter, Depends, HTTPException
from pydantic import BaseModel

from . import db
from .acesso import UsuarioOS, exigir
from .auditoria import auditar
from .comum import exigir_conta, lista, num, origem, pode, um
from .datas import limite_retorno
from . import email_envio, ia


class Fornecedor(BaseModel):
    nome: Optional[str] = None
    cidade: Optional[str] = None
    uf: Optional[str] = None
    contato: Optional[str] = None
    telefone: Optional[str] = None
    email: Optional[str] = None
    observacao: Optional[str] = None
    ativo: Optional[bool] = None
    marcas: Optional[List[str]] = None


class JuntarFornecedor(BaseModel):
    manter_id: int
    juntar_id: int


class Vinculo(BaseModel):
    fornecedor_id: int
    origem: str = "equipe"


class Contato(BaseModel):
    nome: Optional[str] = None
    email: Optional[str] = None
    telefone: Optional[str] = None
    cargo: Optional[str] = None
    principal: Optional[bool] = None
    ativo: Optional[bool] = None


class Solicitacao(BaseModel):
    item_id: int
    fornecedor_id: int
    contato_id: Optional[int] = None
    assunto: Optional[str] = None
    texto: Optional[str] = None
    registrar: bool = False


CAMPOS = ("nome", "cidade", "uf", "contato", "telefone", "email", "observacao", "ativo")


def _marcas(conn, fid, nomes):
    conn.execute("delete from fornecedor_marcas where fornecedor_id = %s", (fid,))
    for n in sorted({m.strip().upper() for m in nomes if m and m.strip()}):
        mid = conn.execute("insert into marcas (nome) values (%s) on conflict (nome) do update set nome = excluded.nome returning id",
                           (n,)).fetchone()[0]
        conn.execute("insert into fornecedor_marcas (fornecedor_id, marca_id) values (%s, %s) on conflict do nothing", (fid, mid))


def _fornecedor(conn, fid):
    f = um(conn, """select f.*, coalesce((select array_agg(m.nome order by m.nome) from fornecedor_marcas fm join marcas m on m.id = fm.marca_id
                    where fm.fornecedor_id = f.id), '{}') marcas,
                    coalesce((select array_agg(n.nome order by n.nome) from fornecedor_nomes n where n.fornecedor_id = f.id), '{}') outros_nomes
                    from fornecedores f where f.id = %s""", (fid,))
    if f:
        f["contatos"] = contatos_do_fornecedor(conn, fid)
    return f


def contatos_do_fornecedor(conn, fid, so_ativos=True):
    return lista(conn, f"""select id, nome, email, telefone, cargo, principal, ativo from fornecedor_contatos
                          where fornecedor_id = %s {'and ativo' if so_ativos else ''}
                          order by principal desc, nome nulls last, id""", (fid,))


def destinatario(conn, f, contato_id=None):
    """Para quem vai o pedido: o vendedor escolhido, senao o contato principal, senao o cadastro do fornecedor.
    Devolve o fornecedor com contato/email trocados e o id do contato usado."""
    contatos = contatos_do_fornecedor(conn, f["id"])
    if contato_id:
        c = next((x for x in contatos if x["id"] == contato_id), None)
        if not c:
            raise HTTPException(status_code=400, detail="Vendedor nao encontrado neste fornecedor.")
    else:
        c = next((x for x in contatos if x["principal"] and x["email"]), None) or next((x for x in contatos if x["email"]), None)
    if not c:
        return dict(f), None, contatos
    return dict(f) | {"contato": c["nome"], "email": c["email"]}, c["id"], contatos


def formatos_de_valor(v):
    """Formas comuns de escrever um valor em reais, para procurar no texto do e-mail."""
    f = float(v)
    br = f"{f:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return {f"{f:.2f}", f"{f:.2f}".replace(".", ","), br}


def texto_tem_preco(texto: str, precos_compra) -> Optional[str]:
    """Bloqueio da Spec 05: e-mail a fornecedor nunca leva preco. Devolve o motivo, ou None se estiver limpo."""
    if re.search(r"R\$\s*\d", texto, flags=re.I):
        return "O texto tem um valor em reais."
    for p in precos_compra:
        if p is None or float(p) == 0:
            continue
        for forma in formatos_de_valor(p):
            if re.search(r"(?<![\d.,])" + re.escape(forma) + r"(?![\d])", texto):
                return "O texto contem um preco de compra registrado para este produto."
    return None


def _linhas_item(item, produto, recuo="", desc_max=600):
    ref = f"{produto['fabricante'] or ''} {produto['referencia'] or ''}".strip()
    qtd = num(item["quantidade_total"])
    qtd_txt = (f"{qtd:g}" if qtd is not None else "a confirmar") + (f" {item['unidade']}" if item["unidade"] else "")
    linhas = []
    if ref:
        linhas.append(f"{recuo}Fabricante / referencia: {ref}")
    if produto.get("descricao"):
        linhas.append(f"{recuo}Descricao: {produto['descricao'][:desc_max]}")
    linhas.append(f"{recuo}Quantidade: {qtd_txt}")
    return linhas


def rascunho_email(itens, fornecedor, remetente, hoje=None):
    """itens = [(item, produto), ...] do mesmo evento. Um item mantem o texto de sempre; varios viram uma lista.
    A data pedida e o dia util anterior ao termino do evento (o mais cedo entre os itens)."""
    multi = len(itens) > 1
    saudacao = (fornecedor.get("contato") or "").strip() or (fornecedor.get("nome") or "").strip()
    linhas = [f"Ola, {saudacao}," if saudacao else "Ola,", "",
              f"Solicitamos cotacao para {'os itens abaixo' if multi else 'o item abaixo'}:", ""]
    ufs = {it["uf"] for it, _ in itens}
    for n, (it, p) in enumerate(itens, 1):
        if multi:
            linhas.append(f"{n}. {p['nome']}")
            linhas += _linhas_item(it, p, "   ", 300)
            if len(ufs) > 1:
                linhas.append(f"   Local de entrega (UF): {it['uf'] or 'a confirmar'}")
            linhas.append("")
        else:
            linhas.append(f"Item: {p['nome']}")
            linhas += _linhas_item(it, p)
    if not multi or len(ufs) == 1:
        if multi:
            linhas.pop()
        linhas.append(f"Local de entrega (UF): {next(iter(ufs)) or 'a confirmar'}")
    linhas += ["", "Por favor informar preco unitario, IPI, frete, prazo de entrega e validade da proposta"
               + (" de cada item." if multi else ".")]
    prazos = [it["prazo"] for it, _ in itens if it["prazo"]]
    if prazos:
        limites = [x for x in (limite_retorno(pz, hoje) for pz in prazos) if x]
        linhas.append(f"Precisamos do retorno ate {min(limites).strftime('%d/%m/%Y')}." if limites
                      else "Precisamos do retorno o mais breve possivel.")
    linhas += ["", "Obrigado,", remetente]
    nome1 = itens[0][1]["nome"]
    assunto = f"Cotacao: {len(itens)} itens ({nome1[:40]} e outros)" if multi else f"Cotacao: {nome1[:80]}"
    return assunto, "\n".join(linhas)


def registrar_solicitacao(conn, u, itens, f, assunto, texto, contato_id=None):
    """Bloqueia texto com preco e grava um registro por item (o pedido aparece na ficha de cada um).
    Com o envio direto configurado, manda o e-mail na mesma transacao: se o envio falhar, nada fica registrado.
    Devolve (ids, enviado)."""
    enviar = email_envio.configurado()
    if enviar and not (f.get("email") or "").strip():
        raise HTTPException(status_code=400, detail="Este fornecedor nao tem e-mail cadastrado. Cadastre o e-mail para enviar.")
    pids = list({p["id"] for _, p in itens})
    precos = [x["preco_compra"] for x in lista(conn, """
        select cv.preco_compra from cotacao_valores cv join cotacoes c on c.id = cv.cotacao_id join itens i on i.id = c.item_id
        where i.produto_id = any(%s) union all select preco_compra from historico_importado where produto_id = any(%s)""", (pids, pids))]
    motivo = texto_tem_preco(assunto + "\n" + texto, precos)
    if motivo:
        raise HTTPException(status_code=400, detail=f"Envio bloqueado. {motivo} Retire o valor e tente de novo.")
    sids = []
    for it, _ in itens:
        sid = conn.execute("insert into solicitacoes_cotacao (item_id, fornecedor_id, contato_id, enviada_por, assunto, texto, canal) values (%s, %s, %s, %s, %s, %s, %s) returning id",
                           (it["id"], f["id"], contato_id, u.id, assunto, texto, "email_enviado" if enviar else "email")).fetchone()[0]
        auditar(conn, origem=origem(u), entidade="solicitacao_cotacao", entidade_id=sid, acao="criar", user_id=u.id,
                depois={"item_id": it["id"], "fornecedor_id": f["id"], "itens_no_email": len(itens), "enviado_pelo_sistema": enviar})
        sids.append(sid)
    if enviar:
        try:
            email_envio.enviar(f["email"].strip(), assunto, texto, responder_para=u.email, copia=u.email)
        except email_envio.EnvioFalhou as e:
            raise HTTPException(status_code=502, detail=str(e))
    return sids, enviar


ORDEM_FORNECEDORES = {"nome": "upper(f.nome)", "cidade": "upper(f.cidade)", "produtos": "produtos", "ganhas": "ganhas",
                      "contatos": "contatos"}


def rotas_fornecedores() -> APIRouter:
    r = APIRouter(prefix="/os")

    @r.get("/fornecedores")
    def listar(busca: Optional[str] = None, marca: Optional[str] = None, inativos: bool = False,
               com_contato: bool = False, ordem: str = "nome", desc: bool = False,
               u: UsuarioOS = Depends(exigir("fila.ver"))):
        cond, par = ["true"], []
        if com_contato:
            # quem tem vendedor ativo ou e-mail/telefone no cadastro: da para pedir cotacao
            cond.append("""(nullif(trim(f.email), '') is not null or nullif(trim(f.telefone), '') is not null
                           or exists (select 1 from fornecedor_contatos fc where fc.fornecedor_id = f.id and fc.ativo
                                      and (nullif(trim(fc.email), '') is not null or nullif(trim(fc.telefone), '') is not null)))""")
        coluna = ORDEM_FORNECEDORES.get(ordem, ORDEM_FORNECEDORES["nome"])
        direcao = "desc nulls last" if desc else "asc nulls last"
        if not inativos:
            cond.append("f.ativo")
        if busca and busca.strip():
            b = f"%{busca.strip()}%"
            cond.append("(f.nome ilike %s or f.cidade ilike %s or exists (select 1 from fornecedor_nomes n where n.fornecedor_id = f.id and n.nome ilike %s))")
            par += [b, b, b]
        if marca and marca.strip():
            cond.append("exists (select 1 from fornecedor_marcas fm join marcas m on m.id = fm.marca_id where fm.fornecedor_id = f.id and m.nome = %s)")
            par.append(marca.strip().upper())
        with db.conexao() as conn:
            rows = lista(conn, f"""select f.id, f.nome, f.cidade, f.uf,
                f.contato, f.telefone, f.email, f.ativo, pc.nome vendedor_nome, pc.email vendedor_email, pc.telefone vendedor_telefone,
                (select count(*) from fornecedor_contatos fc where fc.fornecedor_id = f.id and fc.ativo) contatos,
                coalesce((select array_agg(m.nome order by m.nome) from fornecedor_marcas fm join marcas m on m.id = fm.marca_id where fm.fornecedor_id = f.id), '{{}}') marcas,
                (select count(*) from produto_fornecedores pf where pf.fornecedor_id = f.id) produtos,
                (select count(*) from cotacoes c join resultados rs on rs.cotacao_id = c.id where c.fornecedor_id = f.id) com_resultado,
                (select count(*) from cotacoes c join resultados rs on rs.cotacao_id = c.id where c.fornecedor_id = f.id and rs.resultado = 'ganha') ganhas
                from fornecedores f
                left join lateral (select fc.nome, fc.email, fc.telefone from fornecedor_contatos fc
                                   where fc.fornecedor_id = f.id and fc.ativo order by fc.principal desc, fc.id limit 1) pc on true
                where {' and '.join(cond)} order by {coluna} {direcao}, f.nome limit 500""", par)
            marcas = [m["nome"] for m in lista(conn, "select nome from marcas order by nome")]
        return {"fornecedores": rows, "marcas": marcas}

    @r.post("/fornecedores", status_code=201)
    def criar(body: Fornecedor, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        nome = (body.nome or "").strip()
        if not nome:
            raise HTTPException(status_code=400, detail="Nome obrigatorio.")
        with db.conexao() as conn:
            igual = um(conn, """select f.id, f.nome from fornecedores f where upper(f.nome) = upper(%s)
                                or exists (select 1 from fornecedor_nomes n where n.fornecedor_id = f.id and upper(n.nome) = upper(%s)) limit 1""",
                       (nome, nome))
            if igual:
                raise HTTPException(status_code=409, detail=f"Ja existe: {igual['nome']} (id {igual['id']}).")
            fid = conn.execute("""insert into fornecedores (nome, cidade, uf, contato, telefone, email, observacao)
                                  values (%s, %s, %s, %s, %s, %s, %s) returning id""",
                               (nome, body.cidade, (body.uf or None) and body.uf.upper(), body.contato, body.telefone,
                                body.email, body.observacao)).fetchone()[0]
            if body.marcas is not None:
                _marcas(conn, fid, body.marcas)
            if any((x or "").strip() for x in (body.contato, body.email, body.telefone)):
                conn.execute("insert into fornecedor_contatos (fornecedor_id, nome, email, telefone, principal) values (%s, %s, %s, %s, true)",
                             (fid, (body.contato or "").strip() or None, (body.email or "").strip() or None, (body.telefone or "").strip() or None))
            depois = _fornecedor(conn, fid)
            auditar(conn, origem=origem(u), entidade="fornecedor", entidade_id=fid, acao="criar", user_id=u.id,
                    depois={k: depois[k] for k in CAMPOS + ("marcas",)})
        return depois

    @r.post("/fornecedores/{fid}/contatos", status_code=201)
    def novo_contato(fid: int, body: Contato, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        dados = {k: (v.strip() if isinstance(v, str) else v) for k, v in body.model_dump().items()}
        if not (dados["nome"] or dados["email"] or dados["telefone"]):
            raise HTTPException(status_code=400, detail="Informe ao menos nome, e-mail ou telefone do vendedor.")
        if dados["email"] and "@" not in dados["email"]:
            raise HTTPException(status_code=400, detail="E-mail invalido.")
        with db.conexao() as conn:
            if not um(conn, "select 1 x from fornecedores where id = %s", (fid,)):
                raise HTTPException(status_code=404, detail="Fornecedor nao encontrado.")
            tem = um(conn, "select count(*) n from fornecedor_contatos where fornecedor_id = %s and ativo", (fid,))["n"]
            principal = bool(dados["principal"]) or tem == 0
            if principal:
                conn.execute("update fornecedor_contatos set principal = false where fornecedor_id = %s", (fid,))
            cid = conn.execute("""insert into fornecedor_contatos (fornecedor_id, nome, email, telefone, cargo, principal)
                                  values (%s, %s, %s, %s, %s, %s) returning id""",
                               (fid, dados["nome"] or None, dados["email"] or None, dados["telefone"] or None, dados["cargo"] or None,
                                principal)).fetchone()[0]
            auditar(conn, origem=origem(u), entidade="fornecedor", entidade_id=fid, acao="alterar", user_id=u.id,
                    depois={"contato_criado": cid, "nome": dados["nome"], "email": dados["email"]})
            return {"contatos": contatos_do_fornecedor(conn, fid)}

    @r.patch("/contatos/{cid}")
    def alterar_contato(cid: int, body: Contato, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        dados = {k: (v.strip() if isinstance(v, str) else v) for k, v in body.model_dump(exclude_unset=True).items()}
        if dados.get("email") and "@" not in dados["email"]:
            raise HTTPException(status_code=400, detail="E-mail invalido.")
        with db.conexao() as conn:
            c = um(conn, "select * from fornecedor_contatos where id = %s", (cid,))
            if not c:
                raise HTTPException(status_code=404, detail="Vendedor nao encontrado.")
            if dados.get("principal"):
                conn.execute("update fornecedor_contatos set principal = false where fornecedor_id = %s", (c["fornecedor_id"],))
            if dados.get("ativo") is False:
                dados["principal"] = False
            for k in ("nome", "email", "telefone", "cargo", "principal", "ativo"):
                if k in dados:
                    conn.execute(f"update fornecedor_contatos set {k} = %s where id = %s", (dados[k] if dados[k] != "" else None, cid))
            auditar(conn, origem=origem(u), entidade="fornecedor", entidade_id=c["fornecedor_id"], acao="alterar", user_id=u.id,
                    antes={k: c[k] for k in dados if k in c}, depois=dados | {"contato_id": cid})
            return {"contatos": contatos_do_fornecedor(conn, c["fornecedor_id"])}

    @r.get("/fornecedores/{fid}")
    def detalhe(fid: int, u: UsuarioOS = Depends(exigir("fila.ver"))):
        with db.conexao() as conn:
            f = _fornecedor(conn, fid)
            if not f:
                raise HTTPException(status_code=404, detail="Fornecedor nao encontrado.")
            f["produtos"] = lista(conn, """select p.id, p.nome, p.fabricante, p.referencia, pf.origem, pf.confirmado_em
                                           from produto_fornecedores pf join produtos p on p.id = pf.produto_id
                                           where pf.fornecedor_id = %s order by pf.confirmado_em desc limit 200""", (fid,))
        return f

    @r.patch("/fornecedores/{fid}")
    def alterar(fid: int, body: Fornecedor, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        dados = body.model_dump(exclude_unset=True)
        marcas = dados.pop("marcas", None)
        if "nome" in dados and not (dados["nome"] or "").strip():
            raise HTTPException(status_code=400, detail="Nome obrigatorio.")
        with db.conexao() as conn:
            antes = _fornecedor(conn, fid)
            if not antes:
                raise HTTPException(status_code=404, detail="Fornecedor nao encontrado.")
            for k, v in dados.items():
                if k in CAMPOS:
                    conn.execute(f"update fornecedores set {k} = %s where id = %s", (v.strip() if isinstance(v, str) else v, fid))
            if marcas is not None:
                _marcas(conn, fid, marcas)
            depois = _fornecedor(conn, fid)
            auditar(conn, origem=origem(u), entidade="fornecedor", entidade_id=fid, acao="alterar", user_id=u.id,
                    antes={k: antes[k] for k in CAMPOS + ("marcas",)}, depois={k: depois[k] for k in CAMPOS + ("marcas",)})
        return depois

    @r.post("/fornecedores/juntar")
    def juntar(body: JuntarFornecedor, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        """Duas escritas do mesmo fornecedor viram um cadastro. O nome juntado fica guardado como variacao."""
        if body.manter_id == body.juntar_id:
            raise HTTPException(status_code=400, detail="Escolha dois cadastros diferentes.")
        with db.conexao() as conn:
            a, b = _fornecedor(conn, body.manter_id), _fornecedor(conn, body.juntar_id)
            if not a or not b:
                raise HTTPException(status_code=404, detail="Fornecedor nao encontrado.")
            k, j = body.manter_id, body.juntar_id
            conn.execute("insert into fornecedor_nomes (fornecedor_id, nome, confirmado_por) values (%s, %s, %s) on conflict do nothing", (k, b["nome"], u.id))
            conn.execute("insert into fornecedor_nomes (fornecedor_id, nome, confirmado_por) select %s, nome, %s from fornecedor_nomes where fornecedor_id = %s on conflict do nothing", (k, u.id, j))
            conn.execute("insert into fornecedor_marcas (fornecedor_id, marca_id) select %s, marca_id from fornecedor_marcas where fornecedor_id = %s on conflict do nothing", (k, j))
            conn.execute("insert into produto_fornecedores (produto_id, fornecedor_id, origem, confirmado_por, confirmado_em) "
                         "select produto_id, %s, origem, confirmado_por, confirmado_em from produto_fornecedores where fornecedor_id = %s on conflict do nothing", (k, j))
            conn.execute("update cotacoes set fornecedor_id = %s where fornecedor_id = %s", (k, j))
            conn.execute("update solicitacoes_cotacao set fornecedor_id = %s where fornecedor_id = %s", (k, j))
            conn.execute("update sugestoes_web set fornecedor_id = %s where fornecedor_id = %s", (k, j))
            # contatos vao junto (o delete abaixo apagaria em cascata); e-mail repetido fica so o do cadastro mantido
            tem_principal = conn.execute("select 1 from fornecedor_contatos where fornecedor_id = %s and principal", (k,)).fetchone()
            conn.execute("""update fornecedor_contatos c set fornecedor_id = %s, principal = case when %s then false else c.principal end
                            where c.fornecedor_id = %s and not exists (select 1 from fornecedor_contatos x
                              where x.fornecedor_id = %s and lower(coalesce(x.email, '')) = lower(coalesce(c.email, '')) and c.email is not null)""",
                         (k, bool(tem_principal), j, k))
            conn.execute("""update fornecedor_contatos c set principal = false where c.fornecedor_id = %s and c.principal
                            and exists (select 1 from fornecedor_contatos x where x.fornecedor_id = c.fornecedor_id and x.principal and x.id < c.id)""", (k,))
            conn.execute("""update fornecedores a set cidade = coalesce(a.cidade, b.cidade), uf = coalesce(a.uf, b.uf),
                            contato = coalesce(a.contato, b.contato), telefone = coalesce(a.telefone, b.telefone),
                            email = coalesce(a.email, b.email), observacao = coalesce(a.observacao, b.observacao)
                            from fornecedores b where a.id = %s and b.id = %s""", (k, j))
            conn.execute("delete from sugestoes_fornecedor where fornecedor_id = %s", (j,))
            conn.execute("delete from fornecedores where id = %s", (j,))
            auditar(conn, origem=origem(u), entidade="fornecedor", entidade_id=k, acao="alterar", user_id=u.id,
                    antes={"juntado": {"id": j, "nome": b["nome"]}}, depois={"mantido": a["nome"]})
            return _fornecedor(conn, k)

    # ---------- vinculo com produto ----------
    @r.get("/produtos/{pid}/fornecedores")
    def do_produto(pid: int, u: UsuarioOS = Depends(exigir("fila.ver"))):
        with db.conexao() as conn:
            p = um(conn, "select id, fabricante from produtos where id = %s", (pid,))
            if not p:
                raise HTTPException(status_code=404, detail="Produto nao encontrado.")
            vinc = lista(conn, """
                select f.id, f.nome, f.cidade, f.uf, f.contato, f.telefone, f.email, pf.origem, pf.confirmado_em,
                  up.preco_compra ultimo_preco, up.criada_em ultimo_preco_em,
                  (select count(*) from cotacoes c join resultados rs on rs.cotacao_id = c.id join itens i on i.id = c.item_id
                   where c.fornecedor_id = f.id and i.produto_id = %s and rs.resultado = 'ganha')
                  + (select count(*) from historico_importado h where h.produto_id = %s and h.status = 'ganha'
                     and upper(f.nome) = any(regexp_split_to_array(upper(coalesce(h.fornecedor_texto, '')), '\s*/\s*|\s+E\s+|\s*\+\s*'))) ganhas
                from produto_fornecedores pf join fornecedores f on f.id = pf.fornecedor_id
                left join lateral (
                  select * from (
                    select cv.preco_compra, c.criada_em from cotacoes c join cotacao_valores cv on cv.cotacao_id = c.id
                    join itens i on i.id = c.item_id where c.fornecedor_id = f.id and i.produto_id = %s and cv.preco_compra is not null
                    and c.situacao <> 'substituida'
                    union all
                    select h.preco_compra, h.data_ref::timestamp at time zone 'America/Sao_Paulo' from historico_importado h
                    where h.produto_id = %s and h.preco_compra > 0
                      and upper(f.nome) = any(regexp_split_to_array(upper(coalesce(h.fornecedor_texto, '')), '\s*/\s*|\s+E\s+|\s*\+\s*'))
                  ) x order by criada_em desc nulls last limit 1) up on true
                where pf.produto_id = %s order by f.nome""", (pid, pid, pid, pid, pid))
            sug = lista(conn, """
                select f.id, f.nome, f.cidade, f.uf, 'Atende a marca ' || m.nome as fonte
                from marcas m join fornecedor_marcas fm on fm.marca_id = m.id join fornecedores f on f.id = fm.fornecedor_id and f.ativo
                where m.nome = upper(%s)
                  and not exists (select 1 from produto_fornecedores pf where pf.produto_id = %s and pf.fornecedor_id = f.id)
                  and not exists (select 1 from sugestoes_fornecedor s where s.produto_id = %s and s.fornecedor_id = f.id and s.situacao = 'descartada')
                order by f.nome limit 20""", (p["fabricante"] or "", pid, pid)) if p["fabricante"] else []
            from .buscas import sugestoes_web_abertas
            web = sugestoes_web_abertas(conn, pid)
        for v in vinc:
            preco = v.pop("ultimo_preco")
            if pode(u, "preco_compra.ver"):
                v["ultimo_preco"] = num(preco)
            else:
                v.pop("ultimo_preco_em", None)
        return {"vinculados": vinc, "sugestoes": sug, "sugestoes_web": web, "busca_web_ativa": ia.configurada()}

    @r.post("/produtos/{pid}/fornecedores", status_code=201)
    def vincular(pid: int, body: Vinculo, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        if body.origem not in ("historia", "marca", "busca", "equipe"):
            raise HTTPException(status_code=400, detail="Origem invalida.")
        with db.conexao() as conn:
            if not um(conn, "select 1 x from produtos where id = %s", (pid,)) or not um(conn, "select 1 x from fornecedores where id = %s", (body.fornecedor_id,)):
                raise HTTPException(status_code=404, detail="Produto ou fornecedor nao encontrado.")
            conn.execute("insert into produto_fornecedores (produto_id, fornecedor_id, origem, confirmado_por) values (%s, %s, %s, %s) on conflict do nothing",
                         (pid, body.fornecedor_id, body.origem, u.id))
            conn.execute("""insert into sugestoes_fornecedor (produto_id, fornecedor_id, fonte, situacao, por) values (%s, %s, %s, 'confirmada', %s)
                            on conflict (produto_id, fornecedor_id) do update set situacao = 'confirmada', por = excluded.por, em = now()""",
                         (pid, body.fornecedor_id, body.origem, u.id))
            conn.execute("select atualizar_abas(%s)", ([pid],))
            auditar(conn, origem=origem(u), entidade="produto_fornecedor", entidade_id=f"{pid}:{body.fornecedor_id}", acao="criar",
                    user_id=u.id, depois={"produto_id": pid, "fornecedor_id": body.fornecedor_id, "origem": body.origem})
        return {"produto_id": pid, "fornecedor_id": body.fornecedor_id}

    @r.delete("/produtos/{pid}/fornecedores/{fid}")
    def desvincular(pid: int, fid: int, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        with db.conexao() as conn:
            n = conn.execute("delete from produto_fornecedores where produto_id = %s and fornecedor_id = %s", (pid, fid)).rowcount
            if not n:
                raise HTTPException(status_code=404, detail="Vinculo nao encontrado.")
            conn.execute("select atualizar_abas(%s)", ([pid],))
            auditar(conn, origem=origem(u), entidade="produto_fornecedor", entidade_id=f"{pid}:{fid}", acao="excluir", user_id=u.id,
                    antes={"produto_id": pid, "fornecedor_id": fid})
        return {"removido": True}

    @r.post("/produtos/{pid}/sugestoes/{fid}/descartar")
    def descartar(pid: int, fid: int, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        with db.conexao() as conn:
            conn.execute("""insert into sugestoes_fornecedor (produto_id, fornecedor_id, fonte, situacao, por) values (%s, %s, 'marca', 'descartada', %s)
                            on conflict (produto_id, fornecedor_id) do update set situacao = 'descartada', por = excluded.por, em = now()""",
                         (pid, fid, u.id))
            auditar(conn, origem=origem(u), entidade="sugestao_fornecedor", entidade_id=f"{pid}:{fid}", acao="alterar", user_id=u.id,
                    depois={"situacao": "descartada"})
        return {"descartada": True}

    # ---------- solicitacao de cotacao por e-mail ----------
    @r.post("/solicitacoes")
    def solicitar(body: Solicitacao, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        """Sem `registrar`, devolve o rascunho. Com `registrar`, valida que nao ha preco no texto e guarda na ficha.
        O envio em si sai da caixa de e-mail da pessoa (o front abre o programa de e-mail); nao ha servico de envio contratado."""
        with db.conexao() as conn:
            it = um(conn, "select * from itens where id = %s", (body.item_id,))
            if not it:
                raise HTTPException(status_code=404, detail="Item nao encontrado.")
            exigir_conta(u, it["contas"])
            f = um(conn, "select id, nome, contato, email from fornecedores where id = %s", (body.fornecedor_id,))
            if not f:
                raise HTTPException(status_code=404, detail="Fornecedor nao encontrado.")
            p = um(conn, "select id, nome, descricao, fabricante, referencia from produtos where id = %s", (it["produto_id"],))
            f, contato_id, contatos = destinatario(conn, f, body.contato_id)
            assunto, texto = rascunho_email([(it, p)], f, u.nome or u.email)
            if not body.registrar:
                return {"assunto": assunto, "texto": texto, "para": f["email"], "registrada": False,
                        "envio_direto": email_envio.configurado(), "contato_id": contato_id, "contatos": contatos}
            assunto, texto = (body.assunto or assunto).strip(), (body.texto or texto).strip()
            sids, enviado = registrar_solicitacao(conn, u, [(it, p)], f, assunto, texto, contato_id)
        return {"id": sids[0], "assunto": assunto, "texto": texto, "para": f["email"], "registrada": True, "enviado": enviado}

    @r.get("/itens/{item_id}/solicitacoes")
    def solicitacoes(item_id: int, u: UsuarioOS = Depends(exigir("fila.ver"))):
        with db.conexao() as conn:
            it = um(conn, "select contas from itens where id = %s", (item_id,))
            if not it:
                raise HTTPException(status_code=404, detail="Item nao encontrado.")
            exigir_conta(u, it["contas"])
            return lista(conn, """select s.id, s.enviada_em, s.assunto, f.nome fornecedor, coalesce(nullif(us.nome, ''), us.email) por
                                  from solicitacoes_cotacao s join fornecedores f on f.id = s.fornecedor_id
                                  left join usuarios us on us.user_id = s.enviada_por where s.item_id = %s order by s.enviada_em desc""", (item_id,))

    return r
