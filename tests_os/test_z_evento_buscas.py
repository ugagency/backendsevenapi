"""Data limite em dia util, pedido de cotacao por evento (varios itens), busca de fornecedor na internet e
sugestao da IA na conferencia. A IA e simulada; nada sai para a internet.
Roda depois de test_integracao (o nome comeca com z) porque acrescenta itens e fornecedores ao banco de teste."""
import os
from datetime import date

import psycopg
import pytest
from fastapi.testclient import TestClient

from os_api import auth, buscas, db, ia
from os_api.auth import Usuario
from os_api.config import Config
from os_api.datas import dia_util_anterior, feriados, limite_retorno, pascoa
from os_api.fornecedores import rascunho_email
from os_api.main import criar_app


def test_dia_util_anterior():
    assert pascoa(2027) == date(2027, 3, 28)
    assert date(2026, 11, 20) in feriados(2026)  # Consciencia Negra
    assert dia_util_anterior(date(2026, 12, 7)) == date(2026, 12, 4)   # segunda -> sexta
    assert dia_util_anterior(date(2026, 12, 10)) == date(2026, 12, 9)  # quinta -> quarta
    assert dia_util_anterior(date(2026, 12, 28)) == date(2026, 12, 24)  # segunda -> quinta (25 e feriado)
    assert dia_util_anterior(date(2027, 2, 10)) == date(2027, 2, 5)  # quarta de cinzas -> sexta antes do Carnaval
    assert limite_retorno(date(2026, 12, 7), hoje=date(2026, 12, 2)) == date(2026, 12, 4)
    assert limite_retorno(date(2026, 12, 3), hoje=date(2026, 12, 3)) is None  # ja passou: pedir o mais breve
    assert limite_retorno(None) is None


def _it(i, prazo, uf="MG"):
    return ({"id": i, "quantidade_total": 2, "unidade": "PC", "uf": uf, "prazo": prazo},
            {"id": i, "nome": f"PECA {i}", "descricao": None, "fabricante": "SKF", "referencia": f"R{i}"})


def test_rascunho_um_e_varios_itens():
    f = {"contato": "Ana"}
    a, t = rascunho_email([_it(1, date(2026, 12, 7))], f, "Karen", hoje=date(2026, 12, 2))
    assert t.startswith("Ola, Ana,")
    assert rascunho_email([_it(1, None)], {"contato": None, "nome": "ROLAMENTOS BETIM"}, "K")[1].startswith("Ola, ROLAMENTOS BETIM,")
    assert a == "Cotacao: PECA 1" and "o item abaixo" in t and "ate 04/12/2026" in t and "Local de entrega (UF): MG" in t
    a, t = rascunho_email([_it(1, date(2026, 12, 7)), _it(2, date(2026, 12, 10))], f, "Karen", hoje=date(2026, 12, 2))
    assert a.startswith("Cotacao: 2 itens") and "1. PECA 1" in t and "2. PECA 2" in t and "de cada item" in t
    assert "ate 04/12/2026" in t  # o mais cedo entre os itens
    assert t.count("Local de entrega") == 1
    _, t = rascunho_email([_it(1, date(2026, 12, 7)), _it(2, date(2026, 12, 7), uf="SP")], f, "Karen", hoje=date(2026, 12, 2))
    assert t.count("Local de entrega") == 2
    _, t = rascunho_email([_it(1, date(2026, 12, 2))], f, "Karen", hoje=date(2026, 12, 2))
    assert "o mais breve possivel" in t


def test_extrair_json():
    assert ia.extrair_json('Aqui:\n```json\n{"a": {"b": 1}}\n```') == {"a": {"b": 1}}
    assert ia.extrair_json("nada") is None


URL = os.getenv("OS_TEST_DATABASE_URL")
integ = pytest.mark.skipif(not URL, reason="OS_TEST_DATABASE_URL nao definida")


@pytest.fixture(scope="module")
def app():
    cfg = Config(database_url=URL, schema="os_homolog", supabase_url="https://x", supabase_key="k", cors_origens=())
    a = criar_app(cfg)
    with TestClient(a) as c:
        yield c
    db.encerrar()


@pytest.fixture(scope="module")
def ids():
    with psycopg.connect(URL) as conn:
        return {e.split("@")[0]: str(i) for i, e in conn.execute("select user_id, email from os_homolog.usuarios").fetchall()}


@pytest.fixture()
def como(app, ids, monkeypatch):
    def _entrar(quem):
        auth.limpar_cache()
        monkeypatch.setattr(auth, "_validar_no_supabase", lambda c, t: Usuario(ids[quem], f"{quem}@teste"))
        app.headers.update({"Authorization": f"Bearer {quem}"})
        return app
    return _entrar


@pytest.fixture(scope="module")
def evento():
    """Evento T1001 com dois produtos e um fornecedor que atende os dois."""
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        q = lambda s, *a: conn.execute(s, a)
        p1 = q("select produto_id from os_homolog.itens where numero_evento = 'T1001'").fetchone()[0]
        p2 = q("select id from os_homolog.produtos where id <> %s and juntado_em is null order by id limit 1", p1).fetchone()[0]
        q("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, quantidade_total, unidade, uf)
             select %s, numero_evento, contas, prazo, 4, 'PC', uf from os_homolog.itens where numero_evento = 'T1001'
             on conflict do nothing""", p2)
        f = q("insert into os_homolog.fornecedores (nome, email) values ('FORNEC EVENTO', 'f@x.com') "
              "on conflict (upper(nome)) do update set email = excluded.email returning id").fetchone()[0]
        for p in (p1, p2):
            q("insert into os_homolog.produto_fornecedores (produto_id, fornecedor_id, origem) values (%s, %s, 'equipe') on conflict do nothing", p, f)
        itens = [r[0] for r in q("select id from os_homolog.itens where numero_evento = 'T1001' order by id").fetchall()]
    return {"f": f, "itens": itens, "p1": p1, "p2": p2}


@integ
def test_evento_e_pedido_com_varios_itens(como, evento):
    c = como("cotacao1")
    d = c.get("/os/eventos/T1001").json()
    assert len(d["itens"]) == 2
    f = next(x for x in d["fornecedores"] if x["id"] == evento["f"])
    assert sorted(f["atende"]) == evento["itens"]
    ficha = c.get(f"/os/itens/{evento['itens'][0]}").json()
    assert ficha["itens_no_evento"] == 2
    assert c.get("/os/eventos/T1003").status_code == 404  # conta fora do acesso
    corpo = {"fornecedor_id": evento["f"], "item_ids": evento["itens"]}
    r = c.post("/os/eventos/T1001/solicitacoes", json=corpo).json()
    assert r["registrada"] is False and "1. " in r["texto"] and "2. " in r["texto"]
    r = c.post("/os/eventos/T1001/solicitacoes", json=corpo | {"registrar": True, "texto": r["texto"] + "\nValor R$ 10,00"})
    assert r.status_code == 400  # preco no texto bloqueia
    r = c.post("/os/eventos/T1001/solicitacoes", json=corpo | {"registrar": True}).json()
    assert r["registrada"] and len(r["ids"]) == 2
    d = c.get("/os/eventos/T1001").json()
    f = next(x for x in d["fornecedores"] if x["id"] == evento["f"])
    assert len(f["pedidos"]) == 2
    assert c.post("/os/eventos/T1001/solicitacoes", json=corpo | {"item_ids": [999999]}).status_code == 400
    assert como("suporte").post("/os/eventos/T1001/solicitacoes", json=corpo).status_code == 403


@integ
def test_busca_de_fornecedor_na_internet(como, evento, monkeypatch):
    visto = {}

    def falso(sistema, usuario, web=False, max_resultados=8):
        visto.update(usuario=usuario, web=web)
        return {"texto": '{"fornecedores":[{"nome":"Rolamentos Minas Ltda","site":"https://rolminas.com.br","cidade":"Contagem",'
                         '"uf":"mg","telefone":"(31) 3333-0000","email":"vendas@rolminas.com.br","fonte":"https://rolminas.com.br/skf",'
                         '"motivo":"Distribuidor SKF em MG"},{"nome":"FORNEC EVENTO","site":"x"},{"site":"sem nome"}]}',
                "fontes": [{"url": "https://rolminas.com.br/skf", "titulo": "SKF"}]}
    monkeypatch.setattr(buscas.ia, "chamar", falso)
    c = como("cotacao1")
    pid = evento["p1"]
    r = c.post(f"/os/produtos/{pid}/buscar-fornecedores")
    assert r.status_code == 200, r.text
    d = r.json()
    assert visto["web"] and "R$" not in visto["usuario"] and "preco" not in visto["usuario"].lower()
    assert d["encontrados"] == 2
    novo = next(s for s in d["sugestoes_web"] if s["nome"] == "Rolamentos Minas Ltda")
    ja = next(s for s in d["sugestoes_web"] if s["nome"] == "FORNEC EVENTO")
    assert novo["uf"] == "MG" and novo["fonte_url"].startswith("https://") and ja["fornecedor_id"] == evento["f"] and ja["site"] is None
    assert c.post(f"/os/produtos/{pid}/buscar-fornecedores").status_code == 429  # nao repete em seguida
    assert len(c.get(f"/os/produtos/{pid}/fornecedores").json()["sugestoes_web"]) == 2
    fid = c.post(f"/os/sugestoes-web/{novo['id']}/confirmar").json()["fornecedor_id"]
    vinc = c.get(f"/os/produtos/{pid}/fornecedores").json()
    assert any(v["id"] == fid and v["origem"] == "busca" for v in vinc["vinculados"])
    assert [s["id"] for s in vinc["sugestoes_web"]] == [ja["id"]]
    assert c.post(f"/os/sugestoes-web/{novo['id']}/confirmar").status_code == 404
    assert c.post(f"/os/sugestoes-web/{ja['id']}/descartar").json()["ok"]
    assert como("suporte").post(f"/os/produtos/{pid}/buscar-fornecedores").status_code == 403


@integ
def test_busca_sem_chave(como, evento, monkeypatch):
    monkeypatch.delenv("OS_OPENROUTER_KEY", raising=False)
    r = como("admin").post(f"/os/produtos/{evento['p2']}/buscar-fornecedores")
    assert r.status_code == 503 and "OS_OPENROUTER_KEY" in r.json()["detail"]


@integ
def test_sugestao_da_ia_na_conferencia(como, evento, monkeypatch):
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        alvo = conn.execute("select id, nome from os_homolog.produtos where id = %s", (evento["p1"],)).fetchone()
        novo = conn.execute("""insert into os_homolog.produtos (nome, descricao, nivel, metodo, assinatura)
                               values (%s, 'item novo para conferir', 'conferir', 'regra', 'teste-ia-conf') returning id""",
                            (alvo[1] + " NOVO",)).fetchone()[0]
    enviado = {}

    def falso(sistema, usuario, web=False, max_resultados=8, timeout=None):
        enviado["u"] = usuario
        return {"texto": f'{{"produto_id": {alvo[0]}, "confianca": "alta", "motivo": "Mesmo fabricante e referencia."}}', "fontes": []}
    monkeypatch.setattr(buscas.ia, "chamar", falso)
    c = como("admin")
    d = c.post(f"/os/conferencia/{novo}/sugestao-ia").json()
    assert d["sugestao"]["id"] == alvo[0] and d["confianca"] == "alta" and f"id {alvo[0]}:" in enviado["u"]

    monkeypatch.setattr(buscas.ia, "chamar", lambda *a, **k: {"texto": '{"produto_id": 123456789}', "fontes": []})
    assert c.post(f"/os/conferencia/{novo}/sugestao-ia").json()["sugestao"] is None  # id fora da lista e ignorado
    assert como("suporte").post(f"/os/conferencia/{novo}/sugestao-ia").status_code == 403


def test_validar_extracao_descarta_invencao():
    from os_api.identificacao_ia import ref_chave, validar_extracao
    texto = "ROLAMENTO RIGIDO ESFERAS 6205 2RS MARCA SKF"
    ok = validar_extracao({"classe": "referencia", "fabricante": "SKF", "referencia": "6205-2RS", "especificacao": "25x52x15"}, texto)
    assert ok["classe"] == "referencia" and ok["referencia"] == "6205-2RS"
    inventado = validar_extracao({"classe": "referencia", "fabricante": "NSK", "referencia": "9999-ZZ", "especificacao": ""}, texto)
    assert inventado["classe"] == "insuficiente" and inventado["fabricante"] is None and inventado["referencia"] is None
    assert validar_extracao({"classe": "xyz"}, texto)["classe"] == "insuficiente"
    assert ref_chave(" skf ", "6205-2RS") == "SKF|62052RS"


def _novo_conferir(conn, nome, desc, assin):
    return conn.execute("""insert into os_homolog.produtos (nome, descricao, nivel, metodo, assinatura)
                           values (%s, %s, 'conferir', 'codigo', %s) returning id""", (nome, desc, assin)).fetchone()[0]


@integ
def test_ia_identifica_o_passivo_da_conferencia(como, evento, monkeypatch, app):
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        conn.execute("update os_homolog.produtos set ia_processado_em = now() where nivel = 'conferir'")  # so os deste teste
        com_ref = _novo_conferir(conn, "ROL ESF", "ROLAMENTO RIGIDO ESFERAS 6205 2RS MARCA SKF", "t-ia-1")
        espec = _novo_conferir(conn, "PARAF SEXT", "PARAFUSO SEXTAVADO M12X50 ACO INOX A2 DIN 933", "t-ia-2")
        vago = _novo_conferir(conn, "PECA REPOSICAO", "PECA DE REPOSICAO CONFORME AMOSTRA", "t-ia-3")
        alvo = conn.execute("select id from os_homolog.produtos where id = %s", (evento["p1"],)).fetchone()[0]
    respostas = {
        "6205": '{"classe":"referencia","fabricante":"SKF","referencia":"6205 2RS","tipo":"rolamento","especificacao":"rigido de esferas","termos_busca":["ROLAMENTO"]}',
        "M12X50": '{"classe":"especificacao","tipo":"parafuso sextavado","especificacao":"M12x50 inox A2 DIN 933","termos_busca":["PARAFUSO"]}',
        "AMOSTRA": '{"classe":"insuficiente","tipo":"peca","termos_busca":["ROLAMENTO"]}',
    }

    def falso(sistema, usuario, web=False, max_resultados=8, timeout=None):
        if "Recebe a descricao de um item novo" in sistema:
            return {"texto": f'{{"produto_id": {alvo}, "confianca": "media", "motivo": "Parece o mesmo."}}', "fontes": []}
        chave = next(k for k in respostas if k in usuario)
        return {"texto": respostas[chave], "fontes": []}
    monkeypatch.setattr(ia, "chamar", falso)
    monkeypatch.setenv("OS_OPENROUTER_KEY", "x")
    monkeypatch.setenv("OS_TAREFAS_TOKEN", "segredo")
    assert app.post("/os/tarefas/ia", headers={"X-Tarefa-Token": "errado"}).status_code == 401
    r = app.post("/os/tarefas/ia", headers={"X-Tarefa-Token": "segredo"}).json()
    assert r["processados"] == 3 and r["referencia"] == 1 and r["especificacao"] == 1 and r["insuficiente"] == 1
    assert app.post("/os/tarefas/ia", headers={"X-Tarefa-Token": "segredo"}).json()["processados"] == 0  # nada pendente
    with psycopg.connect(su) as conn:
        q = lambda i: conn.execute("select nivel, metodo, fabricante, referencia, ref_chave from os_homolog.produtos where id = %s", (i,)).fetchone()
        assert q(com_ref) == ("provavel", "ia", "SKF", "6205 2RS", "SKF|62052RS")
        assert q(espec)[:2] == ("provavel", "ia") and q(vago)[:2] == ("conferir", "codigo")
        assert conn.execute("select candidato_id, origem from os_homolog.sugestoes_ia_produto where produto_id = %s", (vago,)).fetchone() == (alvo, "auto")
    st = como("admin").get("/os/admin/ia/status").json()
    assert st["identificados_pela_ia"] >= 2 and st["sugestoes_prontas"] >= 1 and st["pendentes"] == 0
    assert como("suporte").get("/os/admin/ia/status").status_code == 403
    c = como("admin")
    assert c.post(f"/os/conferencia/{com_ref}", json={"acao": "voltar_conferencia"}).status_code == 200
    with psycopg.connect(su) as conn:
        assert conn.execute("select nivel, metodo from os_homolog.produtos where id = %s", (com_ref,)).fetchone() == ("conferir", "pessoa")
    lista_conf = c.get("/os/conferencia").json()["produtos"]
    assert all("sugestao_ia" in x for x in lista_conf)


@integ
def test_envio_direto_do_email(como, evento, monkeypatch):
    from os_api import email_envio
    enviados = []

    class SMTPFalso:
        falhar = False

        def __init__(self, host, porta, timeout=None):
            assert host == "smtp.gmail.com" and porta == 587

        def __enter__(self):
            return self

        def __exit__(self, *a):
            return False

        def starttls(self, context=None):
            pass

        def login(self, u, s):
            assert u == "ssysbot@gmail.com" and s == "senha-app"

        def send_message(self, msg):
            if SMTPFalso.falhar:
                raise email_envio.smtplib.SMTPServerDisconnected("caiu")
            enviados.append(msg)
    monkeypatch.setattr(email_envio.smtplib, "SMTP", SMTPFalso)
    for k, v in {"OS_SMTP_HOST": "smtp.gmail.com", "OS_SMTP_USUARIO": "ssysbot@gmail.com", "OS_SMTP_SENHA": "senha-app"}.items():
        monkeypatch.setenv(k, v)
    c = como("cotacao1")
    corpo = {"fornecedor_id": evento["f"], "item_ids": evento["itens"]}
    assert c.post("/os/eventos/T1001/solicitacoes", json=corpo).json()["envio_direto"] is True
    r = c.post("/os/eventos/T1001/solicitacoes", json=corpo | {"registrar": True}).json()
    assert r["enviado"] is True and len(enviados) == 1
    m = enviados[0]
    assert m["To"] == "f@x.com" and m["Cc"] == "cotacao1@teste" and m["Reply-To"] == "cotacao1@teste"
    assert "Seven Suprimentos" in m["From"] and "R$" not in m.get_content()
    su = URL.replace("os_app@", "postgres@")
    conta = lambda: psycopg.connect(su).execute("select count(*) from os_homolog.solicitacoes_cotacao where canal = 'email_enviado'").fetchone()[0]
    antes = conta()
    SMTPFalso.falhar = True
    r = c.post("/os/eventos/T1001/solicitacoes", json=corpo | {"registrar": True})
    assert r.status_code == 502 and "Nada foi registrado" in r.json()["detail"] and conta() == antes


@integ
def test_divisao_dos_itens(como, ids):
    adm = como("admin")
    eq = adm.get("/os/equipe").json()["equipe"]
    alvo = next(p for p in eq if p["user_id"] == ids["cotacao1"])
    abertos = adm.get("/os/fila", params={"responsavel": "sem"}).json()["itens"]
    assert abertos
    um_item = abertos[0]["id"]
    assert como("cotacao1").post("/os/fila/distribuir", json={"item_ids": [um_item], "user_id": alvo["user_id"]}).status_code == 403
    adm = como("admin")  # o cliente e o mesmo; volta a ser o admin
    r = adm.post("/os/fila/distribuir", json={"item_ids": [um_item], "user_id": alvo["user_id"]})
    assert r.status_code == 200, r.text
    r = r.json()
    assert r["distribuidos"] + len(r["sem_acesso_a_filial"]) == 1
    if r["distribuidos"]:
        meus = como("cotacao1").get("/os/fila", params={"responsavel": "meus"}).json()["itens"]
        assert um_item in [i["id"] for i in meus]
        assert como("cotacao1").get("/os/fila/cartoes").json()["seus_itens"] >= 1
    adm = como("admin")
    auto = adm.post("/os/fila/distribuir-automatico", json={"user_ids": [p["user_id"] for p in eq]}).json()
    assert auto["distribuidos"] >= 0 and len(auto["por_pessoa"]) == len(eq)
    assert adm.get("/os/fila", params={"responsavel": "sem", "situacao": "abertos", "andamento": "a_cotar"}).json()["total"] == auto["sem_pessoa_com_acesso"]
    painel = {i["chave"]: i for i in adm.get("/os/painel").json()["indicadores"]}
    assert "por_responsavel" in painel and "declinio_motivos" in painel


@integ
def test_lancamento_na_fila(como, evento):
    c = como("cotacao1")
    fila = c.get("/os/fila", params={"lancamento": True, "busca": "T1001"}).json()["itens"]
    it = next(i for i in fila if i["id"] == evento["itens"][0])
    assert any(f["id"] == evento["f"] for f in it["fornecedores_lista"])
    assert c.post(f"/os/itens/{it['id']}/cotacoes", json={"fornecedor_id": evento["f"], "preco_compra": 10, "preco_venda": 15}).status_code == 201
    it = next(i for i in c.get("/os/fila", params={"lancamento": True, "busca": "T1001", "situacao": "todos"}).json()["itens"] if i["id"] == evento["itens"][0])
    assert it["cotacao_atual"]["preco_compra"] == 10 and it["cotacao_atual"]["fornecedor_id"] == evento["f"]
    assert "fornecedores_lista" not in c.get("/os/fila").json()["itens"][0]
    sup = como("suporte").get("/os/fila", params={"lancamento": True, "busca": "T1001", "situacao": "todos"}).json()["itens"]
    assert all((i["cotacao_atual"] or {}).get("preco_compra") is None for i in sup)  # suporte nao ve preco


@integ
def test_varios_vendedores(como, evento, monkeypatch):
    c = como("cotacao1")
    fid = evento["f"]
    antes = c.get(f"/os/fornecedores/{fid}").json()["contatos"]
    r = c.post(f"/os/fornecedores/{fid}/contatos", json={"nome": "Felipe", "email": "felipe@x.com", "telefone": "31 9999"}).json()
    felipe = next(x for x in r["contatos"] if x["nome"] == "Felipe")
    assert felipe["principal"] == (len(antes) == 0)
    r = c.post(f"/os/fornecedores/{fid}/contatos", json={"nome": "Fabricio", "email": "fabricio@x.com", "principal": True}).json()
    fab = next(x for x in r["contatos"] if x["nome"] == "Fabricio")
    assert fab["principal"] and sum(1 for x in r["contatos"] if x["principal"]) == 1
    assert c.post(f"/os/fornecedores/{fid}/contatos", json={"email": "sem-arroba"}).status_code == 400
    d = c.post("/os/eventos/T1001/solicitacoes", json={"fornecedor_id": fid, "item_ids": evento["itens"]}).json()
    assert d["para"] == "fabricio@x.com" and d["texto"].startswith("Ola, Fabricio,") and d["contato_id"] == fab["id"]
    d = c.post("/os/eventos/T1001/solicitacoes", json={"fornecedor_id": fid, "item_ids": evento["itens"], "contato_id": felipe["id"]}).json()
    assert d["para"] == "felipe@x.com" and d["texto"].startswith("Ola, Felipe,")
    r = c.patch(f"/os/contatos/{fab['id']}", json={"ativo": False}).json()
    assert all(x["id"] != fab["id"] for x in r["contatos"])
    assert c.post("/os/eventos/T1001/solicitacoes", json={"fornecedor_id": fid, "item_ids": evento["itens"], "contato_id": 999999}).status_code == 400
    assert como("suporte").post(f"/os/fornecedores/{fid}/contatos", json={"nome": "X"}).status_code == 403


@integ
def test_divisao_por_marca_e_por_dia(como, monkeypatch):
    """Mesma marca no mesmo dia vai para a mesma pessoa; item novo da marca segue o dono do dia; no dia seguinte a marca roda."""
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        q = lambda s, *a: conn.execute(s, a)
        contas = q("select contas from os_homolog.itens where numero_evento = 'T1001' limit 1").fetchone()[0]
        prods = {}
        for nome, fab in (("DISJ A", "ABB  teste"), ("CONT B", "abb teste"), ("MOTOR C", "WEG TESTE"), ("SEM MARCA D", None)):
            prods[nome] = q("insert into os_homolog.produtos (nome, fabricante, nivel, assinatura) values (%s, %s, 'provavel', %s) returning id", nome, fab, 'teste-marca-' + nome).fetchone()[0]
        novos = []
        for i, (nome, pid) in enumerate(prods.items()):
            novos.append(q("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, quantidade_total, unidade)
                              values (%s, %s, %s, current_date + 5, 1, 'PC') returning id""", pid, f"M{900 + i}", contas).fetchone()[0])
        q("delete from os_homolog.distribuicao_grupo_dia")
    adm = como("admin")
    eq = [p for p in adm.get("/os/equipe").json()["equipe"] if set(p["contas"]) & set(contas)][:2]
    assert len(eq) == 2
    r = adm.post("/os/fila/distribuir-automatico", json={"user_ids": [p["user_id"] for p in eq], "redistribuir": True})
    assert r.status_code == 200, r.text
    dono = lambda iid: psycopg.connect(su).execute("select responsavel_id::text from os_homolog.itens where id = %s", (iid,)).fetchone()[0]
    assert dono(novos[0]) == dono(novos[1])  # ABB e "abb  teste" sao a mesma marca
    dono_abb = dono(novos[0])
    dia = adm.get("/os/fila/equipe-do-dia").json()
    assert dia["ativa"] and any("ABB TESTE" in p["marcas"] for p in dia["pessoas"])
    # item novo da marca, capturado depois: o robo distribui para o mesmo dono do dia
    with psycopg.connect(su, autocommit=True) as conn:
        extra = conn.execute("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, quantidade_total, unidade)
                                values (%s, 'M999', %s, current_date + 5, 1, 'PC') returning id""", (prods["DISJ A"], contas)).fetchone()[0]
    monkeypatch.setenv("OS_TAREFAS_TOKEN", "tk")
    assert adm.post("/os/tarefas/distribuir", headers={"X-Tarefa-Token": "x"}).status_code == 401
    assert adm.post("/os/tarefas/distribuir", headers={"X-Tarefa-Token": "tk"}).json()["distribuidos"] >= 1
    assert dono(extra) == dono_abb
    # dia seguinte: o mapa de hoje vira o de ontem; com a carga zerada, ABB vai para a outra pessoa
    with psycopg.connect(su, autocommit=True) as conn:
        conn.execute("delete from os_homolog.distribuicao_grupo_dia where dia < current_date")
        conn.execute("update os_homolog.distribuicao_grupo_dia set dia = dia - 1")
        conn.execute("update os_homolog.itens set responsavel_id = null where id = any(%s)", (novos + [extra],))
    adm.post("/os/fila/distribuir-automatico", json={"user_ids": [p["user_id"] for p in eq]})
    assert dono(novos[0]) != dono_abb and dono(novos[0]) == dono(novos[1]) == dono(extra)
    assert adm.delete("/os/fila/equipe-do-dia").json()["ativa"] is False


@integ
def test_divisao_mantem_o_evento_inteiro(como, monkeypatch):
    """O evento vai inteiro para uma pessoa, pela marca com mais itens nele; item que chega depois segue quem ja tem o evento."""
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        q = lambda s, *a: conn.execute(s, a)
        contas = q("select contas from os_homolog.itens where numero_evento = 'T1001' limit 1").fetchone()[0]
        pid = lambda nome, fab: q("insert into os_homolog.produtos (nome, fabricante, nivel, assinatura) values (%s, %s, 'provavel', %s) "
                                  "on conflict (assinatura) do update set fabricante = excluded.fabricante returning id", nome, fab, 'teste-ev-' + nome).fetchone()[0]
        novo = lambda ev, p: q("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, quantidade_total, unidade)
                                  values (%s, %s, %s, current_date + 5, 1, 'PC') returning id""", p, ev, contas).fetchone()[0]
        mistos = [novo("E500", pid("EV A1", "SKF EV")), novo("E500", pid("EV A2", "SKF EV")), novo("E500", pid("EV B1", "NSK EV")),
                  novo("E500", pid("EV C1", None))]
        so_nsk = novo("E501", pid("EV B2", "NSK EV"))
        q("delete from os_homolog.distribuicao_grupo_dia")
    adm = como("admin")
    eq = [p for p in adm.get("/os/equipe").json()["equipe"] if set(p["contas"]) & set(contas)][:2]
    assert len(eq) == 2
    assert adm.post("/os/fila/distribuir-automatico", json={"user_ids": [p["user_id"] for p in eq], "redistribuir": True}).status_code == 200
    dono = lambda iid: psycopg.connect(su).execute("select responsavel_id::text from os_homolog.itens where id = %s", (iid,)).fetchone()[0]
    assert len({dono(i) for i in mistos}) == 1 and dono(mistos[0]) is not None  # o evento nao se divide
    na_fila = [x for x in adm.get("/os/fila", params={"busca": "E500"}).json()["itens"] if x["numero_evento"] == "E500"]
    assert na_fila and all(x["itens_no_evento"] == 4 for x in na_fila)  # cada item mostra o tamanho do evento
    dia = adm.get("/os/fila/equipe-do-dia").json()
    dono_skf = next(p for p in dia["pessoas"] if "SKF EV" in p["marcas"])
    assert dono_skf["user_id"] == dono(mistos[0])  # a marca do evento e a que tem mais itens nele
    assert all("NSK EV" not in p["marcas"] or p["user_id"] == dono(so_nsk) for p in dia["pessoas"])
    with psycopg.connect(su, autocommit=True) as conn:
        extra = conn.execute("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, quantidade_total, unidade)
                                select produto_id, 'E500', contas, prazo, 2, 'PC' from os_homolog.itens where id = %s
                                on conflict do nothing returning id""", (so_nsk,)).fetchone()
    if extra:
        monkeypatch.setenv("OS_TAREFAS_TOKEN", "tk")
        adm.post("/os/tarefas/distribuir", headers={"X-Tarefa-Token": "tk"})
        assert dono(extra[0]) == dono(mistos[0])  # item novo de NSK, mas o evento ja e de quem tem a SKF
    adm.delete("/os/fila/equipe-do-dia")


@integ
def test_cotada_sem_pedido_e_taxa_de_vitoria(como):
    """O Coupa so avisa ganho: cotada sem pedido N dias depois do encerramento conta como nao ganha; ganho pode ser desfeito."""
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        contas = conn.execute("select contas from os_homolog.itens where numero_evento = 'T1001' limit 1").fetchone()[0]
        pid = conn.execute("insert into os_homolog.produtos (nome, nivel, assinatura) values ('ITEM RESULTADO', 'provavel', 'teste-resultado') returning id").fetchone()[0]
        velho, novo = [conn.execute("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, andamento)
                                       values (%s, %s, %s, current_date - %s, 'enviada') returning id""", (pid, ev, contas, d)).fetchone()[0]
                       for ev, d in (("R1", 40), ("R2", 3))]
    adm = como("admin")
    assert adm.put("/os/admin/parametros/resultado.dias_sem_ganho", json={"valor": 0}).status_code == 400
    assert adm.put("/os/admin/parametros/resultado.dias_sem_ganho", json={"valor": 20}).status_code == 200
    assert adm.get(f"/os/itens/{velho}").json()["item"]["sem_pedido"] is True
    assert adm.get(f"/os/itens/{novo}").json()["item"]["sem_pedido"] is False
    sem = [i["id"] for i in adm.get("/os/fila", params={"situacao": "todos", "andamento": "sem_pedido", "busca": "ITEM RESULTADO"}).json()["itens"]]
    aguard = [i["id"] for i in adm.get("/os/fila", params={"situacao": "todos", "andamento": "aguardando_pedido", "busca": "ITEM RESULTADO"}).json()["itens"]]
    assert sem == [velho] and aguard == [novo]
    vit = lambda: {i["chave"]: i for i in adm.get("/os/painel").json()["indicadores"]}["vitoria"]["detalhe"]
    antes = vit()
    assert adm.post(f"/os/itens/{velho}/resultado", json={"resultado": "ganha", "pedido_venda": "PO-9"}).json()["andamento"] == "ganha"
    assert vit() != antes and "20 dias" in vit()
    assert adm.post(f"/os/itens/{velho}/resultado", json={"resultado": "cotada"}).json()["andamento"] == "enviada"
    assert vit() == antes


def test_carga_base_nov2026_pseudo_fornecedor_e_data_texto():
    from os_api import carga_base as cb
    assert cb.nomes_fornecedor("WEIR — NECESSITA VALIDAÇÃO") == ["WEIR"]
    assert cb.nomes_fornecedor("ABB (VER GUSTAVO)") == ["ABB"]
    assert cb.nomes_fornecedor("SEM DESCRIÇÃO") == [] and cb.nomes_fornecedor("MARCA NAO ENCONTRADA") == []
    assert cb.nomes_fornecedor("SEMIKRON") == ["SEMIKRON"] and cb.nomes_fornecedor("FATTO/BAWEX") == ["FATTO", "BAWEX"]
    from datetime import date
    assert cb._data("25/09/26") == date(2026, 9, 25) and cb._data("31/02/26") is None


@integ
def test_desempenho_como_power_bi(como):
    """Linhas a trabalhar, apresentadas ao cliente, media por dia util e status por motivo, pelo prazo no mes."""
    from datetime import date
    from os_api.datas import dia_util
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        contas = conn.execute("select contas from os_homolog.itens where numero_evento = 'T1001' limit 1").fetchone()[0]
        pid = conn.execute("insert into os_homolog.produtos (nome, nivel, assinatura) values ('ITEM DESEMPENHO', 'provavel', 'teste-desemp') returning id").fetchone()[0]
        ids = [conn.execute("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, andamento, quantidade_total)
                               values (%s, %s, %s, '2026-09-15', %s, 2) returning id""", (pid, f"D{k}", contas, a)).fetchone()[0]
               for k, a in enumerate(["enviada", "ganha", "declinada", "a_cotar"])]
        conn.execute("insert into os_homolog.declinados (item_id, produto_id, motivo, categoria) values (%s, %s, 'x', 'Fornecedor não respondeu')", (ids[2], pid))
    adm = como("admin")
    r = adm.get("/os/painel/desempenho", params={"mes": "2026-09"}).json()
    assert r["dias_uteis"] == sum(1 for d in range(1, 31) if dia_util(date(2026, 9, d))) == 21
    st = {x["status"]: x["linhas"] for x in r["status"]}
    assert st["Preço apresentado ao cliente"] >= 2 and st["Fornecedor não respondeu"] >= 1
    assert r["pct_apresentado"] == round(100 * r["apresentadas"] / r["linhas"], 2)
    assert adm.get("/os/painel/desempenho", params={"mes": "2026-09", "pessoa": "x"}).status_code == 400


@integ
def test_modo_tv_por_cotador_e_alertas(como):
    """O modo TV traz o mes da equipe, o dia, os numeros de cada cotador e os alertas pelas metas do Admin."""
    su = URL.replace("os_app@", "postgres@")
    adm = como("admin")
    eq = adm.get("/os/equipe").json()["equipe"]
    uid = eq[0]["user_id"]
    with psycopg.connect(su, autocommit=True) as conn:
        contas = conn.execute("select contas from os_homolog.itens where numero_evento = 'T1001' limit 1").fetchone()[0]
        pid = conn.execute("insert into os_homolog.produtos (nome, nivel, assinatura) values ('ITEM TV', 'provavel', 'teste-tv') returning id").fetchone()[0]
        ids = [conn.execute("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, andamento, responsavel_id)
                               values (%s, %s, %s, current_date, %s, %s) returning id""", (pid, f"TV{k}", contas, a, uid)).fetchone()[0]
               for k, a in enumerate(["enviada", "a_cotar", "a_cotar"])]
        conn.execute("insert into os_homolog.item_andamento (item_id, de, para, por) values (%s, 'em_cotacao', 'enviada', %s)", (ids[0], uid))
        conn.execute("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, andamento)
                        values (%s, 'TV9', %s, current_date + 3, 'a_cotar')""", (pid, contas))
    assert adm.put("/os/admin/parametros/tv.metas", json={"valor": {"encerra_hoje_max": 0, "sem_responsavel_max": 0, "x": 1}}).status_code == 400
    assert adm.put("/os/admin/parametros/tv.metas", json={"valor": {"encerra_hoje_max": 0, "sem_responsavel_max": 0, "pct_apresentado_min": 99}}).status_code == 200
    r = adm.get("/os/painel/tv").json()
    eu = next(x for x in r["pessoas"] if x["user_id"] == uid)
    assert eu["apresentadas_hoje"] >= 1 and eu["encerra_hoje"] >= 2 and eu["abertos"] >= 2
    assert r["hoje"]["encerra_hoje"] >= 2 and r["hoje"]["sem_responsavel"] >= 1
    textos = " | ".join(a["texto"] for a in r["alertas"])
    assert "encerram hoje" in textos and "sem responsável" in textos and "abaixo da meta de 99" in textos
    assert len(eu["semana"]) == 5 and len(eu["encerram"]) >= 2 and len(r["hoje"]["por_hora"]) == 12
    assert "serie_dias" in r["mes"] and "ganhas" in r["mes"]


@integ
def test_identificacao_limpa_013():
    """PT | nao vira 'PT'; linha sem codigo com a mesma descricao de um produto com codigo vai para ele; juntar move o historico."""
    su = URL.replace("os_app@", "postgres@")
    desc = "VALVULA ESFERA;MATERIAL:ACO INOX;DIAMETRO:2POL;CONEXAO:ROSCA NPT;PRESSAO:1000PSI - 7Z9K2Q TESTE013"
    with psycopg.connect(su, autocommit=True) as conn:
        q = lambda s, *a: conn.execute(s, a)
        assert q("select os_homolog.desc_norm('PT | ALICATE ISOLADO; TAM: 8POL')").fetchone()[0] == "ALICATE ISOLADO;TAM:8POL"
        q("""insert into public.eventos_coletados (numero_evento, data_evento, uf, descricao, quantidade, unidade, titulo, conta)
             values ('E013A', '31/12/2030', 'MG', %s, '1', 'PC', '99887766 - valvula', 'filial1')""", desc)
        q("select os_homolog.sincronizar(null)")
        com_codigo = q("select produto_id from os_homolog.linha_produto lp join os_homolog.linhas_evento l on l.id = lp.linha_id where l.numero_evento = 'E013A'").fetchone()[0]
        q("""insert into public.eventos_coletados (numero_evento, data_evento, uf, descricao, quantidade, unidade, titulo, conta)
             values ('E013B', '31/12/2030', 'MG', %s, '2', 'PC', 'sem codigo', 'filial1')""", desc)
        q("select os_homolog.sincronizar(null)")
        sem_codigo = q("select produto_id from os_homolog.linha_produto lp join os_homolog.linhas_evento l on l.id = lp.linha_id where l.numero_evento = 'E013B'").fetchone()[0]
        assert sem_codigo == com_codigo
        # juntar move o historico, desfazer devolve
        a = q("insert into os_homolog.produtos (nome, assinatura, nivel) values ('A013', 'teste-013-a', 'certeza') returning id").fetchone()[0]
        h = q("insert into os_homolog.historico_importado (origem, produto_id, preco_compra) values ('teste013', %s, 10) returning id", a).fetchone()[0]
        j = q("select os_homolog.juntar_produto(%s, %s, null, 'teste')", a, com_codigo).fetchone()[0]
        assert q("select produto_id from os_homolog.historico_importado where id = %s", h).fetchone()[0] == com_codigo
        q("select os_homolog.desfazer_juncao(%s, null)", j)
        assert q("select produto_id from os_homolog.historico_importado where id = %s", h).fetchone()[0] == a


@integ
def test_duplicados_codigos_diferentes(como):
    su = URL.replace("os_app@", "postgres@")
    desc = "MOTOR ELETRICO;POTENCIA:5CV;TENSAO:380V;POLOS:4;CARCACA:100L;FABRICANTE/REFERENCIA:WEG TESTE / W22DUP014"
    with psycopg.connect(su, autocommit=True) as conn:
        ids = [conn.execute("insert into os_homolog.produtos (nome, descricao, assinatura, nivel, ref_chave) values ('MOTOR', %s, %s, 'certeza', 'WEG TESTE|W22DUP014') returning id",
                            (desc, a)).fetchone()[0] for a in ("V|99000014", "V|99000015")]
    adm = como("admin")
    gs = [g for g in adm.get("/os/conferencia/duplicados").json()["grupos"] if set(ids) <= set(g["ids"])]
    assert len(gs) >= 1
    assert adm.post(f"/os/conferencia/duplicados/{gs[0]['chave']}/diferentes").status_code == 200
    restantes = [g for g in adm.get("/os/conferencia/duplicados").json()["grupos"] if set(ids) <= set(g["ids"])]
    assert len(restantes) == len(gs) - 1
    if restantes:
        r = adm.post(f"/os/conferencia/duplicados/{restantes[0]['chave']}/juntar", json={"destino_id": ids[0]})
        assert r.status_code == 200, r.text
        assert adm.get("/os/conferencia/juncoes-automaticas").status_code == 200


@integ
def test_desempenho_usa_historico_do_power_bi(como):
    """Mes sem trabalho no Seven OS mostra o historico do Power BI; a pessoa do historico filtra por nome.
    Mes em que a equipe ja trabalhou no OS continua com os numeros do OS."""
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        conn.execute("""insert into os_homolog.desempenho_historico (mes, pessoa, status, linhas) values
            ('2019-05-01', 'ANA', 'Preço apresentado ao cliente', 30), ('2019-05-01', 'ANA', 'Fornecedor não respondeu', 70),
            ('2019-05-01', 'BIA', 'Preço apresentado ao cliente', 10) on conflict do nothing""")
        conn.execute("insert into os_homolog.desempenho_historico_orcado (mes, pessoa, orcado) values ('2019-05-01', 'ANA', 1000.50) on conflict do nothing")
        n = conn.execute("select sum(linhas) from os_homolog.desempenho_historico where mes = '2026-10-01'").fetchone()[0]
    assert n == 8684  # a 015 grava o Power BI de outubro
    adm = como("admin")
    r = adm.get("/os/painel/desempenho", params={"mes": "2019-05"}).json()
    assert r["linhas"] == 110 and r["apresentadas"] == 40 and r["fonte"] == "Power BI da Seven" and r["pessoas_historico"] == ["ANA", "BIA"]
    assert "2019-05" in r["meses"]
    d = adm.get("/os/painel/desempenho", params={"mes": "2019-05", "pessoa": ["hist:ANA"]}).json()
    assert d["linhas"] == 100 and d["apresentadas"] == 30 and d["pct_apresentado"] == 30.0 and d["total_orcado"] == 1000.5
    assert {x["status"]: x["linhas"] for x in d["status"]}["Fornecedor não respondeu"] == 70
    # setembro de 2026 tem trabalho no OS nos dados de teste: vale o OS, nao o historico
    assert adm.get("/os/painel/desempenho", params={"mes": "2026-09"}).json()["pessoas_historico"] == []
    assert adm.get("/os/painel/desempenho", params={"pessoa": ["hist:" + "x" * 80]}).status_code == 400


@integ
def test_vai_cotar_marca_os_itens_do_evento_como_enviados(como):
    """Ao abrir o Coupa, o cotador confirma que vai cotar: os itens marcados viram Enviada; o resto nao muda."""
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        q = lambda s, *a: conn.execute(s, a)
        contas = q("select contas from os_homolog.itens where numero_evento = 'T1001' limit 1").fetchone()[0]
        pid = lambda nome: q("insert into os_homolog.produtos (nome, nivel, assinatura) values (%s, 'provavel', %s) "
                             "on conflict (assinatura) do update set nome = excluded.nome returning id", nome, 'teste-vc-' + nome).fetchone()[0]
        novo = lambda p: q("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, quantidade_total, unidade)
                              values (%s, 'E600', %s, current_date + 5, 1, 'PC') returning id""", p, contas).fetchone()[0]
        a, b = novo(pid("VC A")), novo(pid("VC B"))
    c = como("cotacao")
    assert c.post("/os/eventos/E600/vai-cotar", json={"item_ids": []}).status_code == 400
    assert c.post("/os/eventos/E600/vai-cotar", json={"item_ids": [999999]}).status_code == 400
    r = c.post("/os/eventos/E600/vai-cotar", json={"item_ids": [a]}).json()
    assert r["enviados"] == [a]
    ev = {i["id"]: i["andamento"] for i in c.get("/os/eventos/E600").json()["itens"]}
    assert ev == {a: "enviada", b: "a_cotar"}
    assert c.post("/os/eventos/E600/vai-cotar", json={"item_ids": [a]}).json()["ja_estavam"] == 1
    with psycopg.connect(su) as conn:
        assert conn.execute("select responsavel_id is not null from os_homolog.itens where id = %s", (a,)).fetchone()[0]


@integ
def test_fila_agrupada_por_evento(como):
    itens = como("admin").get("/os/fila", params={"ordem": "evento", "situacao": "todos"}).json()["itens"]
    vistos, anterior = set(), None
    for i in itens:
        if i["numero_evento"] != anterior:
            assert i["numero_evento"] not in vistos  # cada evento aparece num bloco so
            vistos.add(i["numero_evento"]); anterior = i["numero_evento"]
    assert len(vistos) > 1


@integ
def test_fornecedores_com_contato_e_ordem(como):
    c = como("admin")
    todos = c.get("/os/fornecedores").json()["fornecedores"]
    com = c.get("/os/fornecedores", params={"com_contato": True}).json()["fornecedores"]
    assert len(com) <= len(todos)
    assert all(f["email"] or f["telefone"] or f["vendedor_email"] or f["vendedor_telefone"] for f in com)
    for ordem in ("nome", "cidade", "produtos", "ganhas", "contatos"):
        r = c.get("/os/fornecedores", params={"ordem": ordem, "desc": True})
        assert r.status_code == 200, ordem
    prod = [f["produtos"] for f in c.get("/os/fornecedores", params={"ordem": "produtos", "desc": True}).json()["fornecedores"]]
    assert prod == sorted(prod, reverse=True)


@integ
def test_pedido_em_lote_um_email_por_fornecedor(como, evento):
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        contas = conn.execute("select contas from os_homolog.itens where numero_evento = 'T1001' limit 1").fetchone()[0]
        outro = conn.execute("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, quantidade_total, unidade)
                                values (%s, 'L700', %s, current_date + 6, 2, 'PC') returning id""", (evento["p1"], contas)).fetchone()[0]
        p_sem = conn.execute("insert into os_homolog.produtos (nome, nivel, assinatura) values ('LOTE SEM', 'provavel', 'teste-lote-sem') returning id").fetchone()[0]
        sem = conn.execute("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, quantidade_total, unidade)
                              values (%s, 'L701', %s, current_date + 6, 1, 'PC') returning id""", (p_sem, contas)).fetchone()[0]
        antes = conn.execute("select count(*) from os_homolog.solicitacoes_cotacao").fetchone()[0]
    c = como("cotacao1")
    ids = evento["itens"] + [outro, sem]
    r = c.post("/os/lote/pedidos", json={"item_ids": ids}).json()
    f = next(x for x in r["rascunhos"] if x["fornecedor_id"] == evento["f"])
    assert sorted(f["item_ids"]) == sorted(evento["itens"] + [outro])  # dois eventos num e-mail so
    assert [x["id"] for x in r["sem_fornecedor"]] == [sem]
    assert r["registrados"] is None
    r = c.post("/os/lote/pedidos", json={"item_ids": ids, "registrar": True, "fornecedor_ids": [evento["f"]]}).json()
    assert r["registrados"] == [{"fornecedor_id": evento["f"], "ok": True, "enviado": False, "registros": 3}]
    with psycopg.connect(su) as conn:
        assert conn.execute("select count(*) from os_homolog.solicitacoes_cotacao").fetchone()[0] == antes + 3
    assert c.post("/os/lote/pedidos", json={"item_ids": []}).status_code == 400
def test_nome_real_so_o_administrador_ve(como, ids):
    adm = como("admin")
    r = adm.patch(f"/os/admin/usuarios/{ids['cotacao']}", json={"nome_real": "Joao Vitor"})
    assert r.status_code == 200 and r.json()["nome_real"] == "Joao Vitor"
    eq = {p["user_id"]: p for p in adm.get("/os/equipe").json()["equipe"]}
    assert eq[ids["cotacao"]]["nome_real"] == "Joao Vitor"
    eq = {p["user_id"]: p for p in como("cotacao").get("/os/equipe").json()["equipe"]}
    assert "nome_real" not in eq[ids["cotacao"]]
    adm = como("admin")
    assert adm.patch(f"/os/admin/usuarios/{ids['cotacao']}", json={"nome": "Portal1"}).json()["nome_real"] == "Joao Vitor"
    assert adm.patch(f"/os/admin/usuarios/{ids['cotacao']}", json={"nome_real": ""}).json()["nome_real"] == ""


@integ
def test_pedido_em_lote_com_todos_os_itens_e_fornecedor_extra(como, evento):
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        contas = conn.execute("select contas from os_homolog.itens where numero_evento = 'T1001' limit 1").fetchone()[0]
        p = conn.execute("insert into os_homolog.produtos (nome, nivel, assinatura) values ('LOTE TODOS', 'provavel', 'teste-lote-todos') returning id").fetchone()[0]
        solto = conn.execute("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, quantidade_total, unidade)
                                values (%s, 'L800', %s, current_date + 6, 1, 'PC') returning id""", (p, contas)).fetchone()[0]
        extra = conn.execute("insert into os_homolog.fornecedores (nome, email) values ('FORNEC EXTRA LOTE', 'extra@x.com') returning id").fetchone()[0]
    c = como("cotacao1")
    ids = evento["itens"] + [solto]
    r = c.post("/os/lote/pedidos", json={"item_ids": ids, "todos_itens": True}).json()
    f = next(x for x in r["rascunhos"] if x["fornecedor_id"] == evento["f"])
    assert sorted(f["item_ids"]) == sorted(ids) and r["sem_fornecedor"] == []
    r = c.post("/os/lote/pedidos", json={"item_ids": [solto], "extra_fornecedor_ids": [extra]}).json()
    assert [(x["fornecedor_id"], x["item_ids"]) for x in r["rascunhos"]] == [(extra, [solto])]


@integ
def test_evento_com_proposta_obrigatoria_vai_para_a_pessoa_definida(como, ids):
    su = URL.replace("os_app@", "postgres@")
    with psycopg.connect(su, autocommit=True) as conn:
        q = lambda s, *a: conn.execute(s, a)
        q("alter table public.eventos_coletados add column if not exists proposta_obrigatoria text")
        contas = q("select contas from os_homolog.itens where numero_evento = 'T1001' limit 1").fetchone()[0]
        conta = q("select conta from public.eventos_coletados where numero_evento = 'T1001' limit 1").fetchone()[0]
        q("insert into public.eventos_coletados (conta, numero_evento, titulo, proposta_obrigatoria) values (%s, 'E900', '1', 'Tecnica')", conta)
        pid = lambda n: q("insert into os_homolog.produtos (nome, fabricante, nivel, assinatura) values (%s, 'WEG PROP', 'provavel', %s) "
                          "on conflict (assinatura) do update set nome = excluded.nome returning id", n, 'teste-prop-' + n).fetchone()[0]
        novo = lambda ev, p: q("""insert into os_homolog.itens (produto_id, numero_evento, contas, prazo, quantidade_total, unidade)
                                  values (%s, %s, %s, current_date + 5, 1, 'PC') returning id""", p, ev, contas).fetchone()[0]
        a, b, c_ = novo("E900", pid("PA")), novo("E900", pid("PB")), novo("E901", pid("PC"))
    adm = como("admin")
    assert adm.put("/os/admin/parametros/distribuicao.proposta_obrigatoria", json={"valor": {"user_id": "x"}}).status_code == 400
    assert adm.put("/os/admin/parametros/distribuicao.proposta_obrigatoria", json={"valor": {"user_id": ids["admin"]}}).status_code == 200
    eq = [p for p in adm.get("/os/equipe").json()["equipe"] if p["user_id"] != ids["admin"] and set(p["contas"]) & set(contas)][:2]
    r = adm.post("/os/fila/distribuir-automatico", json={"user_ids": [p["user_id"] for p in eq], "redistribuir": True}).json()
    assert r["eventos_proposta_obrigatoria"] >= 1
    with psycopg.connect(su) as conn:
        dono = lambda i: conn.execute("select responsavel_id::text from os_homolog.itens where id = %s", (i,)).fetchone()[0]
        assert dono(a) == dono(b) == ids["admin"]
        assert dono(c_) != ids["admin"]
    assert adm.get("/os/eventos/E900").json()["proposta_obrigatoria"] == "Tecnica"
    assert adm.get("/os/eventos/E901").json()["proposta_obrigatoria"] is None
    adm.put("/os/admin/parametros/distribuicao.proposta_obrigatoria", json={"valor": {}})
    adm.delete("/os/fila/equipe-do-dia")
