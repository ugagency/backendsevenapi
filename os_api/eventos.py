"""Tela por evento: todos os itens de um evento e um pedido de cotacao por fornecedor cobrindo varios itens."""
from typing import List, Optional

from fastapi import APIRouter, Depends, HTTPException
from pydantic import BaseModel

from . import db
from .acesso import UsuarioOS, exigir
from .distribuicao import PROPOSTAS_OBRIGATORIAS
from .auditoria import auditar
from .comum import lista, num, origem, um
from . import email_envio
from .fornecedores import destinatario, registrar_solicitacao, rascunho_email


class VaiCotar(BaseModel):
    item_ids: List[int]


class PedidoLote(BaseModel):
    item_ids: List[int]
    registrar: bool = False
    fornecedor_ids: Optional[List[int]] = None  # ao registrar: so estes (padrao: todos os que tem e-mail)
    todos_itens: bool = False  # cada fornecedor recebe todos os itens marcados, nao so os que ele atende
    extra_fornecedor_ids: List[int] = []  # fornecedores escolhidos a mao, alem dos vinculados


class SolicitacaoEvento(BaseModel):
    fornecedor_id: int
    contato_id: Optional[int] = None
    item_ids: List[int]
    assunto: Optional[str] = None
    texto: Optional[str] = None
    registrar: bool = False


def _itens_do_evento(conn, u, numero):
    return lista(conn, """
        select i.*, p.nome, p.descricao, p.fabricante, p.referencia, p.nivel,
          (i.prazo < current_date and i.andamento in ('a_cotar','em_cotacao')) expirado
        from itens i join produtos p on p.id = i.produto_id
        where i.numero_evento = %s and i.contas && %s::bigint[] order by p.nome""", (numero, list(u.contas)))


def rotas_eventos() -> APIRouter:
    r = APIRouter(prefix="/os")

    @r.get("/eventos/{numero}")
    def evento(numero: str, u: UsuarioOS = Depends(exigir("fila.ver"))):
        with db.conexao() as conn:
            itens = _itens_do_evento(conn, u, numero)
            if not itens:
                raise HTTPException(status_code=404, detail="Evento nao encontrado ou sem itens visiveis no seu acesso.")
            ids = [i["id"] for i in itens]
            pids = list({i["produto_id"] for i in itens})
            contas = lista(conn, "select id, nome from contas_portal where id = any(%s) order by id",
                           (list({c for i in itens for c in i["contas"]}),))
            vinc = lista(conn, """select pf.produto_id, f.id, f.nome, f.email, f.contato, f.cidade, f.uf
                                  from produto_fornecedores pf join fornecedores f on f.id = pf.fornecedor_id and f.ativo
                                  where pf.produto_id = any(%s)""", (pids,))
            marca = lista(conn, """select p.id produto_id, f.id, f.nome, f.email, f.contato, f.cidade, f.uf
                                   from produtos p join marcas m on m.nome = upper(p.fabricante)
                                   join fornecedor_marcas fm on fm.marca_id = m.id join fornecedores f on f.id = fm.fornecedor_id and f.ativo
                                   where p.id = any(%s)
                                     and not exists (select 1 from produto_fornecedores pf where pf.produto_id = p.id and pf.fornecedor_id = f.id)
                                     and not exists (select 1 from sugestoes_fornecedor s where s.produto_id = p.id and s.fornecedor_id = f.id
                                                     and s.situacao = 'descartada')""", (pids,))
            pedidos = lista(conn, """select item_id, fornecedor_id, max(enviada_em) em from solicitacoes_cotacao
                                     where item_id = any(%s) group by 1, 2""", (ids,))
        por_produto = {}
        for i in itens:
            por_produto.setdefault(i["produto_id"], []).append(i["id"])
        forn = {}
        for tipo, linhas in (("vinculado", vinc), ("marca", marca)):
            for v in linhas:
                f = forn.setdefault(v["id"], {k: v[k] for k in ("id", "nome", "email", "contato", "cidade", "uf")}
                                    | {"atende": [], "sugerido": [], "pedidos": {}})
                alvo = f["atende"] if tipo == "vinculado" else f["sugerido"]
                alvo += [x for x in por_produto.get(v["produto_id"], []) if x not in alvo]
        for pd in pedidos:
            if pd["fornecedor_id"] in forn:
                forn[pd["fornecedor_id"]]["pedidos"][pd["item_id"]] = pd["em"]
        lista_f = sorted(forn.values(), key=lambda f: (-len(f["atende"]), -len(f["sugerido"]), f["nome"]))
        for f in lista_f:
            f["pedidos"] = [{"item_id": k, "em": v} for k, v in f["pedidos"].items()]
        prazos = [i["prazo"] for i in itens if i["prazo"]]
        with db.conexao() as conn:
            prop = um(conn, """select string_agg(distinct v, ' e ') p from (select to_jsonb(e)->>'proposta_obrigatoria' v
                               from public.eventos_coletados e where e.numero_evento = %s) s where v = any(%s)""",
                      (numero, list(PROPOSTAS_OBRIGATORIAS)))
        return {
            "numero_evento": numero, "prazo": min(prazos) if prazos else None, "contas": contas,
            "proposta_obrigatoria": (prop or {}).get("p"),
            "itens": [{"id": i["id"], "produto_id": i["produto_id"], "nome": i["nome"], "fabricante": i["fabricante"],
                       "referencia": i["referencia"], "quantidade": num(i["quantidade_total"]), "unidade": i["unidade"],
                       "uf": i["uf"], "prazo": i["prazo"], "andamento": i["andamento"], "aba": i["aba"],
                       "expirado": bool(i["expirado"]),
                       "fornecedores": sum(1 for f in lista_f if i["id"] in f["atende"])} for i in itens],
            "fornecedores": lista_f,
        }

    @r.post("/eventos/{numero}/solicitacoes")
    def solicitar(numero: str, body: SolicitacaoEvento, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        if not body.item_ids:
            raise HTTPException(status_code=400, detail="Escolha ao menos um item.")
        with db.conexao() as conn:
            itens = {i["id"]: i for i in _itens_do_evento(conn, u, numero)}
            faltam = [x for x in body.item_ids if x not in itens]
            if faltam:
                raise HTTPException(status_code=400, detail="Ha itens que nao sao deste evento ou nao estao no seu acesso.")
            f = um(conn, "select id, nome, contato, email from fornecedores where id = %s", (body.fornecedor_id,))
            if not f:
                raise HTTPException(status_code=404, detail="Fornecedor nao encontrado.")
            escolhidos = [(itens[x], {k: itens[x][k] for k in ("nome", "descricao", "fabricante", "referencia")}
                           | {"id": itens[x]["produto_id"]}) for x in dict.fromkeys(body.item_ids)]
            f, contato_id, contatos = destinatario(conn, f, body.contato_id)
            assunto, texto = rascunho_email(escolhidos, f, u.nome or u.email)
            if not body.registrar:
                return {"assunto": assunto, "texto": texto, "para": f["email"], "registrada": False,
                        "envio_direto": email_envio.configurado(), "contato_id": contato_id, "contatos": contatos}
            assunto, texto = (body.assunto or assunto).strip(), (body.texto or texto).strip()
            ids, enviado = registrar_solicitacao(conn, u, escolhidos, f, assunto, texto, contato_id)
        return {"ids": ids, "assunto": assunto, "texto": texto, "para": f["email"], "registrada": True, "enviado": enviado}

    @r.post("/eventos/{numero}/vai-cotar")
    def vai_cotar(numero: str, body: VaiCotar, u: UsuarioOS = Depends(exigir("cotacao.lancar"))):
        """Pergunta feita ao abrir o evento no Coupa. Os itens confirmados passam a 'Enviada ao Coupa';
        o que ficou desmarcado nao muda (so foi visto)."""
        if not body.item_ids:
            raise HTTPException(status_code=400, detail="Marque ao menos um item que vai cotar.")
        with db.conexao() as conn:
            itens = {i["id"]: i for i in _itens_do_evento(conn, u, numero)}
            faltam = [x for x in body.item_ids if x not in itens]
            if faltam:
                raise HTTPException(status_code=400, detail="Ha itens que nao sao deste evento ou nao estao no seu acesso.")
            mudados = []
            for iid in dict.fromkeys(body.item_ids):
                it = um(conn, "select id, andamento from itens where id = %s for update", (iid,))
                if it["andamento"] not in ("a_cotar", "em_cotacao"):
                    continue
                conn.execute("""update itens set andamento = 'enviada', responsavel_id = coalesce(responsavel_id, %s),
                                atualizado_em = now() where id = %s""", (u.id, iid))
                conn.execute("""update cotacoes set situacao = 'enviada' where id = (
                                  select id from cotacoes where item_id = %s and situacao = 'pronta' order by versao desc limit 1)""", (iid,))
                conn.execute("insert into item_andamento (item_id, de, para, motivo, por) values (%s, %s, 'enviada', %s, %s)",
                             (iid, it["andamento"], "Confirmado ao abrir o evento no Coupa", u.id))
                auditar(conn, origem=origem(u), entidade="item", entidade_id=iid, acao="alterar", user_id=u.id,
                        antes={"andamento": it["andamento"]}, depois={"andamento": "enviada", "via": "vai_cotar"})
                mudados.append(iid)
        return {"numero_evento": numero, "enviados": mudados, "ja_estavam": len(body.item_ids) - len(mudados)}

    @r.post("/lote/pedidos")
    def pedidos_em_lote(body: PedidoLote, u: UsuarioOS = Depends(exigir("fornecedor.vincular"))):
        """Itens escolhidos na fila (de um ou varios eventos) viram um pedido por fornecedor vinculado,
        cada um com todos os itens que aquele fornecedor atende. Sem registrar: so mostra os rascunhos."""
        ids = list(dict.fromkeys(body.item_ids))
        if not ids:
            raise HTTPException(status_code=400, detail="Escolha ao menos um item.")
        if len(ids) > 300:
            raise HTTPException(status_code=400, detail="No maximo 300 itens por lote.")
        with db.conexao() as conn:
            itens = lista(conn, """select i.*, p.nome, p.descricao, p.fabricante, p.referencia from itens i join produtos p on p.id = i.produto_id
                                   where i.id = any(%s) and i.contas && %s::bigint[] order by i.prazo nulls last, p.nome""", (ids, list(u.contas)))
            if len(itens) != len(ids):
                raise HTTPException(status_code=400, detail="Ha itens que nao existem ou nao estao no seu acesso.")
            vinc = lista(conn, """select pf.produto_id, f.id, f.nome, f.email, f.contato from produto_fornecedores pf
                                  join fornecedores f on f.id = pf.fornecedor_id and f.ativo
                                  where pf.produto_id = any(%s) order by f.nome""", (list({i["produto_id"] for i in itens}),))
            grupos = {}
            for v in vinc:
                g = grupos.setdefault(v["id"], {"f": {k: v[k] for k in ("id", "nome", "email", "contato")}, "itens": []})
                g["itens"] += [i for i in itens if i["produto_id"] == v["produto_id"] and i not in g["itens"]]
            if body.extra_fornecedor_ids:
                for f_ in lista(conn, "select id, nome, email, contato from fornecedores where id = any(%s) and ativo",
                                (list(dict.fromkeys(body.extra_fornecedor_ids)),)):
                    grupos.setdefault(f_["id"], {"f": dict(f_), "itens": []})["itens"] = list(itens)  # escolhido a mao: vai tudo
            if body.todos_itens:
                for g in grupos.values():
                    g["itens"] = list(itens)
            rascunhos = []
            for g in grupos.values():
                f, contato_id, _ = destinatario(conn, g["f"])
                par = [(i, {k: i[k] for k in ("nome", "descricao", "fabricante", "referencia")} | {"id": i["produto_id"]}) for i in g["itens"]]
                assunto, texto = rascunho_email(par, f, u.nome or u.email)
                rascunhos.append({"fornecedor_id": f["id"], "fornecedor": f["nome"], "para": (f.get("email") or "").strip() or None,
                                  "contato_id": contato_id, "item_ids": [i["id"] for i, _ in par], "assunto": assunto, "texto": texto,
                                  "_par": par, "_f": f})
        com_f = {i["id"] for i in itens} if body.todos_itens and rascunhos else {i for r_ in rascunhos for i in r_["item_ids"]}
        sem = [{"id": i["id"], "nome": i["nome"], "numero_evento": i["numero_evento"]} for i in itens if i["id"] not in com_f]
        rascunhos.sort(key=lambda x: (-len(x["item_ids"]), x["fornecedor"]))
        resultado = []
        if body.registrar:
            alvo = set(body.fornecedor_ids) if body.fornecedor_ids is not None else {x["fornecedor_id"] for x in rascunhos if x["para"]}
            for x in rascunhos:
                if x["fornecedor_id"] not in alvo:
                    continue
                try:
                    with db.conexao() as conn:  # um fornecedor por vez: se um falhar, os outros seguem
                        sids, enviado = registrar_solicitacao(conn, u, x["_par"], x["_f"], x["assunto"], x["texto"], x["contato_id"])
                    resultado.append({"fornecedor_id": x["fornecedor_id"], "ok": True, "enviado": enviado, "registros": len(sids)})
                except HTTPException as e:
                    resultado.append({"fornecedor_id": x["fornecedor_id"], "ok": False, "erro": e.detail})
        for x in rascunhos:
            x.pop("_par"); x.pop("_f")
        return {"rascunhos": rascunhos, "sem_fornecedor": sem, "envio_direto": email_envio.configurado(),
                "registrados": resultado if body.registrar else None}

    return r
