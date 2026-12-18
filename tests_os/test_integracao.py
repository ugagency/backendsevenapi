"""Testes de integracao: o os_api de verdade contra um Postgres local, conectado como os_app.

Preparar o banco: tests_os/local/preparar.sh
Rodar: OS_TEST_DATABASE_URL="postgresql://os_app@/seven_teste?host=/tmp&port=5544" python -m pytest tests_os -q
Sem a variavel, estes testes sao pulados. So o login (Supabase Auth) e simulado.
"""
import io
import os
import zipfile

import psycopg
import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from os_api import auth, db
from os_api.auth import Usuario
from os_api.config import Config
from os_api.main import criar_app

URL = os.getenv("OS_TEST_DATABASE_URL")
pytestmark = pytest.mark.skipif(not URL, reason="OS_TEST_DATABASE_URL nao definida")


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


def item(c, evento):
    r = c.get("/os/fila", params={"busca": evento, "situacao": "todos"}).json()
    return next(i for i in r["itens"] if i["numero_evento"] == evento)


ESTADO = {}


def test_01_fila_e_visibilidade_por_conta(como):
    c = como("admin")
    r = c.get("/os/fila").json()
    eventos = {i["numero_evento"] for i in r["itens"]}
    assert {"T1001", "T1002", "T1003", "T1004"} <= eventos and "T0900" not in eventos  # expirado fica fora dos abertos
    assert sum(r["abas"].values()) == r["total"]
    t1001 = item(c, "T1001")
    assert t1001["contas"] == [1, 2] and t1001["quantidade"] == 10 and t1001["ocorrencias"] == 3
    assert "valor_estimado" in t1001
    assert c.get("/os/fila", params={"busca": "6205"}).json()["total"] >= 2
    assert c.get("/os/fila", params={"conta": 2}).json()["total"] < r["total"]
    ESTADO.update(t1001=t1001["id"], t1002=item(c, "T1002")["id"], t1003=item(c, "T1003")["id"], t1004=item(c, "T1004")["id"],
                  t0900=item(c, "T0900")["id"], p1=t1001["produto"]["id"], p2=item(c, "T1002")["produto"]["id"],
                  p3=item(c, "T1003")["produto"]["id"])
    c = como("cotacao1")  # so filial1
    eventos = {i["numero_evento"] for i in c.get("/os/fila").json()["itens"]}
    assert "T1003" not in eventos and "T1001" in eventos
    assert c.get(f"/os/itens/{ESTADO['t1003']}").status_code == 404
    assert c.get("/os/fila", params={"conta": 2}).status_code == 403
    assert "valor_estimado" not in item(c, "T1001")
    assert c.get("/os/fila", params={"ordem": "valor"}).status_code == 403


def test_02_ficha(como):
    f = como("cotacao").get(f"/os/itens/{ESTADO['t1001']}").json()
    assert f["produto"]["fabricante"] == "SKF" and f["produto"]["nivel"] == "certeza"
    assert len(f["linhas"]) == 2 and len(f["contas"]) == 2 and f["ocorrencias"] == 3
    assert f["anteriores"] == []  # T0900 e T1004 existem, mas sem cotacao no Seven OS ainda: nao aparecem
    assert [p["id"] for p in f["mesma_referencia"]] == [ESTADO["p2"]]


def test_03_conferencia(como):
    c = como("cotacao")
    conf = c.get("/os/conferencia").json()
    assert ESTADO["p3"] in [p["id"] for p in conf["produtos"]]
    assert como("suporte").post(f"/os/conferencia/{ESTADO['p3']}", json={"acao": "novo_produto"}).status_code == 403
    c = como("cotacao")
    assert c.post(f"/os/conferencia/{ESTADO['p3']}", json={"acao": "xx"}).status_code == 400
    assert c.post(f"/os/conferencia/{ESTADO['p3']}", json={"acao": "novo_produto", "nome": "KIT REPARO BOMBA"}).status_code == 200
    assert ESTADO["p3"] not in [p["id"] for p in c.get("/os/conferencia").json()["produtos"]]
    assert item(como("admin"), "T1003")["aba"] != "conferencia"


def test_04_fornecedores_vinculo_e_abas(como):
    c = como("cotacao")
    assert c.post("/os/fornecedores", json={"nome": ""}).status_code == 400
    f1 = c.post("/os/fornecedores", json={"nome": "Rolamentos Betim", "uf": "mg", "email": "vendas@rolbetim.test", "contato": "Joao"}).json()
    assert f1["uf"] == "MG"
    assert c.post("/os/fornecedores", json={"nome": "ROLAMENTOS BETIM"}).status_code == 409
    f2 = c.post("/os/fornecedores", json={"nome": "Rol. Betim Ltda", "marcas": ["skf", "NSK"]}).json()
    assert f2["marcas"] == ["NSK", "SKF"]
    ESTADO.update(f1=f1["id"], f2=f2["id"])
    pf = c.get(f"/os/produtos/{ESTADO['p1']}/fornecedores").json()
    assert pf["vinculados"] == [] and [s["id"] for s in pf["sugestoes"]] == [f2["id"]] and "SKF" in pf["sugestoes"][0]["fonte"]
    assert c.post(f"/os/produtos/{ESTADO['p1']}/sugestoes/{f2['id']}/descartar").status_code == 200
    assert c.get(f"/os/produtos/{ESTADO['p1']}/fornecedores").json()["sugestoes"] == []
    assert como("suporte").post(f"/os/produtos/{ESTADO['p1']}/fornecedores", json={"fornecedor_id": f1["id"]}).status_code == 403
    c = como("cotacao")
    assert c.post(f"/os/produtos/{ESTADO['p1']}/fornecedores", json={"fornecedor_id": f1["id"]}).status_code == 201
    assert item(c, "T1001")["aba"] == "pronto" and item(c, "T1004")["aba"] == "pronto"
    assert c.get("/os/fila", params={"aba": "pronto"}).json()["total"] >= 2
    # juntar duas escritas do mesmo fornecedor (os contatos do juntado vao junto, sem repetir e-mail nem principal)
    assert c.post(f"/os/fornecedores/{f2['id']}/contatos", json={"nome": "Maria", "email": "maria@rolbetim.test", "principal": True}).status_code == 201
    assert c.post(f"/os/fornecedores/{f2['id']}/contatos", json={"nome": "Joao 2", "email": "VENDAS@rolbetim.test"}).status_code == 201
    j = c.post("/os/fornecedores/juntar", json={"manter_id": f1["id"], "juntar_id": f2["id"]}).json()
    assert "Rol. Betim Ltda" in j["outros_nomes"] and j["marcas"] == ["NSK", "SKF"]
    emails = sorted((x["email"] or "").lower() for x in j["contatos"])
    assert emails == ["maria@rolbetim.test", "vendas@rolbetim.test"] and sum(1 for x in j["contatos"] if x["principal"]) == 1
    assert c.get(f"/os/fornecedores/{f2['id']}").status_code == 404
    assert c.post("/os/fornecedores", json={"nome": "rol. betim ltda"}).status_code == 409  # variacao conhecida nao vira cadastro novo
    lst = c.get("/os/fornecedores", params={"busca": "Rol. Betim"}).json()["fornecedores"]
    assert [x["id"] for x in lst] == [f1["id"]] and lst[0]["produtos"] == 1


def test_05_solicitacao_sem_preco(como):
    c = como("cotacao")
    base = {"item_id": ESTADO["t1001"], "fornecedor_id": ESTADO["f1"]}
    rasc = c.post("/os/solicitacoes", json=base).json()
    assert rasc["registrada"] is False and "6205-2RS" in rasc["texto"] and "R$" not in rasc["texto"] and rasc["para"] == "vendas@rolbetim.test"
    r = c.post("/os/solicitacoes", json={**base, "registrar": True, "texto": rasc["texto"] + "\nTemos alvo de R$ 90,00."})
    assert r.status_code == 400 and "bloqueado" in r.json()["detail"].lower()
    assert c.post("/os/solicitacoes", json={**base, "registrar": True, "texto": rasc["texto"]}).json()["registrada"] is True
    assert len(c.get(f"/os/itens/{ESTADO['t1001']}/solicitacoes").json()) == 1


def test_06_cotacao_alertas_versoes_e_perfis(como):
    c = como("cotacao")
    i4, i1 = ESTADO["t1004"], ESTADO["t1001"]
    assert c.post(f"/os/itens/{i4}/enviar").status_code == 400  # sem cotacao
    r = c.post(f"/os/itens/{i4}/cotacoes", json={"fornecedor_id": ESTADO["f1"], "preco_compra": 100, "ipi": 5, "frete": 2, "preco_venda": 150})
    assert r.status_code == 201
    cot = r.json()["cotacoes"][0]
    assert cot["situacao"] == "pronta" and cot["alertas"] == [] and cot["conta"]
    assert cot["valores"] == {"preco_compra": 100.0, "ipi": 5.0, "frete": 2.0, "preco_venda": 150.0}  # Cotacao: sem margem
    assert item(c, "T1004")["andamento"] == "em_cotacao"
    assert c.post(f"/os/itens/{i4}/enviar").json()["andamento"] == "enviada"
    assert c.post(f"/os/itens/{i4}/resultado", json={"resultado": "talvez"}).status_code == 400
    assert c.post(f"/os/itens/{i4}/resultado", json={"resultado": "ganha", "pedido_venda": "PV-1"}).json()["andamento"] == "ganha"
    # item em dois CNPJs exige dizer qual respondeu
    r = c.post(f"/os/itens/{i1}/cotacoes", json={"fornecedor_id": ESTADO["f1"], "conta_id": 1, "preco_compra": 950, "preco_venda": 1200})
    cot = r.json()["cotacoes"][0]
    assert cot["situacao"] == "rascunho" and [a["tipo"] for a in cot["alertas"]] == ["parece_total"] and cot["alertas"][0]["valor_referencia"] == 100.0
    assert c.post(f"/os/itens/{i1}/enviar").status_code == 400  # alerta aberto bloqueia
    aid = cot["alertas"][0]["id"]
    assert c.post(f"/os/alertas/{aid}/justificar", json={"justificativa": "ok"}).status_code == 400
    j = c.post(f"/os/alertas/{aid}/justificar", json={"justificativa": "Lote minimo de 10, valor do lote confirmado"}).json()
    assert j["cotacoes"][0]["situacao"] == "pronta"
    v2 = c.post(f"/os/itens/{i1}/cotacoes", json={"fornecedor_id": ESTADO["f1"], "conta_id": 1, "preco_compra": 200, "preco_venda": 300}).json()["cotacoes"]
    assert [x["versao"] for x in v2] == [2, 1] and v2[1]["situacao"] == "substituida" and [a["tipo"] for a in v2[0]["alertas"]] == ["divergente"]
    v3 = c.post(f"/os/itens/{i1}/cotacoes", json={"conta_id": 1, "preco_venda": 300}).json()["cotacoes"]
    assert [a["tipo"] for a in v3[0]["alertas"]] == ["sem_preco"]
    assert c.post(f"/os/alertas/{v3[0]['alertas'][0]['id']}/justificar", json={"justificativa": "sem preco mesmo"}).status_code == 400
    v4 = c.post(f"/os/itens/{i1}/cotacoes", json={"fornecedor_id": ESTADO["f1"], "conta_id": 1, "preco_compra": 105, "preco_venda": 150}).json()["cotacoes"]
    assert v4[0]["situacao"] == "pronta" and v4[0]["versao"] == 4
    assert c.post(f"/os/itens/{i1}/cotacoes", json={"conta_id": 99, "preco_compra": 1}).status_code == 400
    assert c.post(f"/os/itens/{i1}/cotacoes", json={"preco_compra": -1}).status_code == 400
    # perfis
    adm = como("admin").get(f"/os/itens/{i1}/cotacoes").json()["cotacoes"][0]["valores"]
    assert adm["margem_pct"] == 30.0 and adm["preco_compra"] == 105.0
    sup = como("suporte").get(f"/os/itens/{i1}/cotacoes").json()["cotacoes"][0]
    assert sup["valores"] == {} and "valor_referencia" not in str(sup)
    assert como("suporte").post(f"/os/itens/{i1}/cotacoes", json={"preco_compra": 1}).status_code == 403
    ficha = como("cotacao").get(f"/os/itens/{i1}").json()
    ant = next(a for a in ficha["anteriores"] if a["numero_evento"] == "T1004")
    assert ant["resultado"] == "ganha" and ant["valores"]["preco_venda"] == 150.0 and "margem_pct" not in ant["valores"]
    assert "preco_compra" not in ant
    assert item(como("admin"), "T1002")["valor_estimado"] is None and item(como("admin"), "T0900")["valor_estimado"] == 6 * 150


def test_07_declinio_guarda_motivo_e_recorrencia(como):
    c = como("cotacao")
    i2 = ESTADO["t1002"]
    assert c.patch(f"/os/itens/{i2}/andamento", json={"para": "declinada"}).status_code == 400
    assert c.patch(f"/os/itens/{i2}/andamento", json={"para": "ganha"}).status_code == 400
    motivos = c.get("/os/listas/motivos-declinio").json()["motivos"]
    assert "Fornecedor não respondeu" in motivos and "Outro" not in motivos  # lista da planilha da Seven (migration 010/012)
    assert c.patch(f"/os/itens/{i2}/andamento", json={"para": "declinada", "motivo": "texto livre"}).status_code == 400  # precisa da lista
    assert c.patch(f"/os/itens/{i2}/andamento", json={"para": "declinada", "categoria": "Outro"}).status_code == 400  # fora da lista
    assert c.patch(f"/os/itens/{i2}/andamento", json={"para": "declinada", "categoria": "Declinei por análise própria", "motivo": "Sem fornecedor homologado"}).status_code == 200
    assert "T1002" not in {i["numero_evento"] for i in c.get("/os/fila").json()["itens"]}
    f = c.get(f"/os/itens/{i2}").json()
    assert f["declinios"][0]["motivo"] == "Declinei por análise própria: Sem fornecedor homologado" and f["andamentos"][0]["para"] == "declinada"
    assert item(c, "T1002")["declinios"] == 1
    assert como("suporte").patch(f"/os/itens/{i2}/andamento", json={"para": "a_cotar"}).status_code == 403
    assert como("cotacao").patch(f"/os/itens/{i2}/andamento", json={"para": "a_cotar"}).status_code == 200


def test_08_juntar_codigos_e_desfazer(como):
    c = como("cotacao")
    r = c.post(f"/os/produtos/{ESTADO['p1']}/juntar", json={"origem_id": ESTADO["p2"]})
    assert r.status_code == 200
    f = c.get(f"/os/itens/{ESTADO['t1001']}").json()
    assert {x["codigo"] for x in f["codigos"]} == {"13900001", "13900002"} and f["ocorrencias"] == 4 and len(f["juncoes"]) == 1
    assert item(c, "T1002")["produto"]["id"] == ESTADO["p1"]
    assert c.post(f"/os/produtos/{ESTADO['p1']}/juntar", json={"origem_id": ESTADO["p2"]}).status_code == 400
    assert c.post(f"/os/juncoes/{r.json()['juncao_id']}/desfazer").status_code == 200
    f = c.get(f"/os/itens/{ESTADO['t1001']}").json()
    assert {x["codigo"] for x in f["codigos"]} == {"13900001"} and f["ocorrencias"] == 3 and f["juncoes"] == []
    assert item(c, "T1002")["produto"]["id"] == ESTADO["p2"]
    assert c.get("/os/produtos", params={"busca": "139000"}).json()[0]["codigos"]


def test_09_painel_por_perfil(como):
    chaves = lambda quem: {i["chave"] for i in como(quem).get("/os/painel").json()["indicadores"]}
    restritos = {"valor_aberto", "margem", "divergencias", "vitoria"}
    assert not (chaves("cotacao") & restritos) and not (chaves("suporte") & restritos)
    adm = {i["chave"]: i for i in como("admin").get("/os/painel").json()["indicadores"]}
    assert restritos <= set(adm)
    assert adm["vitoria"]["disponivel"] is False and "mínimo" in adm["vitoria"]["motivo"]
    assert adm["margem"]["valor"] is not None and adm["capturados"]["valor"] >= 5
    cart = como("cotacao").get("/os/fila/cartoes").json()
    assert "valor_estimado" not in cart and cart["em_aberto"] >= 3 and cart["aguardando_voce"] >= 1
    assert "valor_estimado" in como("supervisor").get("/os/fila/cartoes").json()


def test_10_assistente_respeita_perfil_e_nao_inventa(como):
    r = como("cotacao").post("/os/assistente", json={"pergunta": "Ja cotamos 13900001 e por quanto?"}).json()
    assert r["consulta"] == "historico_produto" and "Compra (un.)" in r["tabela"]["colunas"] and "Margem %" not in r["tabela"]["colunas"]
    assert r["link"].startswith("/os/item/")
    r2 = como("admin").post("/os/assistente", json={"pergunta": "Ja cotamos 13900001 e por quanto?"}).json()
    assert "Margem %" in r2["tabela"]["colunas"]
    r3 = como("suporte").post("/os/assistente", json={"pergunta": "historico de preco do 13900001"}).json()
    assert not ({"Compra (un.)", "Venda (un.)", "Margem %"} & set(r3["tabela"]["colunas"]))
    r4 = como("cotacao").post("/os/assistente", json={"pergunta": "o que encerra em 5 dias sem fornecedor?", "conversa_id": r["conversa_id"]}).json()
    assert r4["consulta"] == "itens_por_prazo" and "sem_fornecedor=1" in r4["link"]
    r5 = como("cotacao").post("/os/assistente", json={"pergunta": "ja cotamos 'peca que nao existe xyz'?"}).json()
    assert r5["tabela"] is None and "Não encontrei" in r5["texto"]
    assert como("cotacao").post("/os/assistente", json={"pergunta": "painel", "conversa_id": 999999}).status_code == 404
    c = como("cotacao")
    assert len(c.get(f"/os/assistente/conversas/{r['conversa_id']}").json()) == 4
    assert como("admin").get(f"/os/assistente/conversas/{r['conversa_id']}").status_code == 404
    with psycopg.connect(URL) as conn:  # nenhuma mensagem guardada carrega valor
        textos = " ".join(t for (t,) in conn.execute("select texto from os_homolog.mensagens").fetchall())
    assert "105" not in textos and "150" not in textos



def test_10b_agente_le_pela_ferramenta_com_o_perfil(como, monkeypatch):
    from os_api import assistente
    monkeypatch.setenv("OS_N8N_ASSISTENTE_URL", "https://n8n.exemplo/webhook/x")
    visto = {}

    def n8n_falso(url, json=None, headers=None, timeout=None):
        cab = {"X-Assistente-Token": json["token"], "Authorization": ""}  # o n8n nao tem o login do usuario
        r = app_cli.post("/os/assistente/ferramenta", json={"consulta": "historico_produto", "termo": "13900001"}, headers=cab)
        visto["dados"] = r.json()
        visto["invalida"] = app_cli.post("/os/assistente/ferramenta", json={"consulta": "drop", "termo": "x"}, headers=cab).json()
        visto["token"] = json["token"]

        class R:
            status_code = 200

            def json(self):
                return {"output": "Sim, ja cotamos esse item."}
        return R()
    monkeypatch.setattr(assistente.httpx, "post", n8n_falso)

    app_cli = como("suporte")
    r = app_cli.post("/os/assistente", json={"pergunta": "ja cotamos 13900001?"}).json()
    assert r["motor"] == "ia" and r["texto"] == "Sim, ja cotamos esse item." and r["consulta"] == "historico_produto"
    assert not ({"Compra (un.)", "Venda (un.)", "Margem %"} & set(visto["dados"]["colunas"]))  # suporte nao ve valores
    assert "erro" in visto["invalida"]
    # sessao encerrada depois da resposta, e sem token nao entra
    assert app_cli.post("/os/assistente/ferramenta", json={"consulta": "indicadores"}, headers={"X-Assistente-Token": visto["token"]}).status_code == 401
    assert app_cli.post("/os/assistente/ferramenta", json={"consulta": "indicadores"}, headers={"X-Assistente-Token": ""}).status_code == 401

    app_cli = como("admin")
    r2 = app_cli.post("/os/assistente", json={"pergunta": "ja cotamos 13900001?"}).json()
    # a tela do admin mostra margem e compra; a IA nunca recebe (proposta e termo 3.1 f)
    assert "Margem %" in r2["tabela"]["colunas"] and "Compra (un.)" in r2["tabela"]["colunas"]
    assert not ({"Compra (un.)", "IPI %", "Frete", "Margem %"} & set(visto["dados"]["colunas"])) and "aviso" in visto["dados"]

def test_11_captura_planilha_e_sincronizacao(como):
    c = como("admin")
    d = c.get("/os/captura/dias").json()
    assert d["ultima_captura"] and d["dias"]
    dia = d["dias"][0]["dia"]
    r = c.get("/os/captura/planilha", params={"data": dia})
    assert r.status_code == 200
    ws = load_workbook(io.BytesIO(r.content)).active
    cab = [x.value for x in ws[1]]
    assert cab == ["Numero do evento", "Titulo", "UF(VALE)", "DATA", "DESCRIÇÃO", "QTDE", "UNID. MED", "pagina de descrição", "Marca", "Filiais"]
    linhas = [[x.value for x in row] for row in ws.iter_rows(min_row=2)]
    t1001 = [l for l in linhas if l[0] == "T1001"]
    assert len(t1001) == 1 and t1001[0][9] == "filial1, filial2" and t1001[0][1] == "13900001"
    uma = load_workbook(io.BytesIO(c.get("/os/captura/planilha", params={"data": dia, "conta": 1}).content)).active
    assert len([x.value for x in uma[1]]) == 9
    assert c.get("/os/captura/planilha", params={"data": "2001-01-01"}).status_code == 404
    assert c.post("/os/captura/sincronizar").json()["linhas_novas"] == 0
    assert c.post("/os/captura/rodar", json={}).status_code == 503


def test_11a_planilha_do_cotador_so_tem_os_eventos_dele(como, ids):
    su = URL.replace("os_app@", "postgres@")
    c = como("cotacao")
    dia = c.get("/os/captura/dias").json()["dias"][0]["dia"]
    with psycopg.connect(su, autocommit=True) as conn:
        antes = conn.execute("select id, responsavel_id from os_homolog.itens").fetchall()
        conn.execute("update os_homolog.itens set responsavel_id = case when numero_evento = 'T1001' then %s::uuid else null end", (ids["cotacao"],))
    try:
        ws = load_workbook(io.BytesIO(c.get("/os/captura/planilha", params={"data": dia}).content)).active
        assert {row[0].value for row in ws.iter_rows(min_row=2)} == {"T1001"}
        tudo = load_workbook(io.BytesIO(como("admin").get("/os/captura/planilha", params={"data": dia}).content)).active
        assert len({row[0].value for row in tudo.iter_rows(min_row=2)}) > 1  # o administrador continua vendo tudo
        with psycopg.connect(su, autocommit=True) as conn:
            conn.execute("update os_homolog.itens set responsavel_id = null")
        assert como("cotacao").get("/os/captura/planilha", params={"data": dia}).status_code == 404
    finally:
        with psycopg.connect(su, autocommit=True) as conn:
            for iid, rid in antes:
                conn.execute("update os_homolog.itens set responsavel_id = %s where id = %s", (rid, iid))


def test_11b_captura_mostra_o_dia_escolhido_e_nao_o_dia_da_gravacao(como):
    """O robo grava em outro dia (capturado_em), mas a tela mostra o dia pedido para a captura (data_inicio)."""
    adm = URL.replace("os_app@", "postgres@")
    with psycopg.connect(adm) as conn:
        alvo = conn.execute("select id from os_homolog.linhas_evento where data_inicio is null and conta_id = 1 order by id limit 1").fetchone()[0]
        conn.execute("update os_homolog.linhas_evento set data_inicio = date '2026-11-20' where id = %s", (alvo,))
        conn.commit()
    try:
        c = como("admin")
        dias = [d["dia"] for d in c.get("/os/captura/dias").json()["dias"]]
        assert "2026-11-20" in dias
        assert c.get("/os/captura/planilha", params={"data": "2026-11-20", "conta": 1}).status_code == 200
    finally:
        with psycopg.connect(adm) as conn:
            conn.execute("update os_homolog.linhas_evento set data_inicio = null where id = %s", (alvo,))
            conn.commit()


def test_12_auditoria_e_exportacoes(como):
    assert como("cotacao").get("/os/auditoria").status_code == 403
    sup = como("suporte").get("/os/auditoria", params={"entidade": "cotacao"}).json()["registros"]
    assert sup and all(x["depois"] is None and x["oculto"] for x in sup)
    adm = como("admin").get("/os/auditoria", params={"entidade": "cotacao"}).json()
    assert adm["registros"][0]["depois"]["preco_compra"] == 105 and adm["registros"][0]["autor"] == "Cotacao"
    assert {"cotacao", "fornecedor", "item", "alerta_preco", "produto"} <= set(adm["entidades"])
    assert como("supervisor").post("/os/admin/exportar-base").status_code == 403
    z = zipfile.ZipFile(io.BytesIO(como("admin").post("/os/admin/exportar-base").content))
    assert {"cotacao_valores.csv", "linhas_evento.csv", "auditoria.csv", "LEIAME.txt"} <= set(z.namelist())
    assert "105" in z.read("cotacao_valores.csv").decode()
    cab = lambda quem: [x.value for x in load_workbook(io.BytesIO(como(quem).get("/os/fila/exportar").content)).active[1]]
    assert "Valor estimado" not in cab("cotacao") and "Valor estimado" in cab("admin")
    with psycopg.connect(URL) as conn:
        assert conn.execute("select count(*) from os_homolog.auditoria where acao = 'exportar'").fetchone()[0] >= 4
        with pytest.raises(psycopg.errors.InsufficientPrivilege):
            conn.execute("update os_homolog.auditoria set justificativa = 'x'")


def test_13_admin_real(como):
    c = como("suporte")
    us = c.get("/os/admin/usuarios").json()
    assert len(us) == 5
    assert c.put("/os/admin/parametros/robo.agenda", json={"valor": {"horarios": ["13:00", "07:00"]}}).json()["valor"] == {"horarios": ["07:00", "13:00"]}
    assert c.put("/os/admin/parametros/alertas.divergencia_pct", json={"valor": 15}).status_code == 200
    conta = c.post("/os/admin/contas", json={"nome": "Filial teste", "cnpj": "11.222.333/0001-81"}).json()
    assert conta["cnpj"] == "11222333000181"
    alvo = next(x for x in us if x["email"] == "cotacao1@teste")
    assert c.patch(f"/os/admin/usuarios/{alvo['user_id']}", json={"contas": [1, conta["id"]]}).json()["contas"] == [1, conta["id"]]
    adm = next(x for x in us if x["email"] == "admin@teste")
    assert c.patch(f"/os/admin/usuarios/{adm['user_id']}", json={"ativo": False}).status_code == 409  # ultimo administrador
    assert c.post("/os/admin/usuarios", json={"email": "ninguem@teste", "perfil": "cotacao"}).status_code == 503  # convite sem URL configurada
    eu = como("cotacao1").get("/os/eu").json()
    assert [x["id"] for x in eu["contas"]] == [1, conta["id"]] and eu["perfil"] == "cotacao"


def test_14_convite(como, app, monkeypatch):
    import dataclasses
    import httpx as _httpx
    from os_api import admin
    with psycopg.connect(URL) as conn:
        novo_id = str(conn.execute("select os_homolog.auth_id_por_email('convidado@novo')").fetchone()[0])
    chamadas = []

    def falso_post(url, headers=None, json=None, timeout=None):
        chamadas.append((url, headers, json))
        return _httpx.Response(201, json={"user_id": novo_id, "ja_existia": False, "modo": json["modo"], "link": "https://convite/abc"})

    monkeypatch.setattr(admin.httpx, "post", falso_post)
    cfg_antes = app.app.state.cfg
    app.app.state.cfg = dataclasses.replace(cfg_antes, convite_url="https://fn/os-convidar", convite_redirect="https://front/definir-senha")
    try:
        c = como("cotacao1")
        assert c.post("/os/admin/usuarios", json={"email": "Pessoa@Fora", "perfil": "cotacao"}).status_code == 403
        assert not chamadas
        c = como("admin")
        assert c.post("/os/admin/usuarios", json={"email": "x@fora", "perfil": "cotacao", "convite": "fax"}).status_code == 400
        r = c.post("/os/admin/usuarios", json={"email": "Pessoa@Fora", "nome": "Pessoa", "perfil": "cotacao", "contas": [1]})
        assert r.status_code == 201, r.text
        d = r.json()
        assert d["link_convite"] == "https://convite/abc" and d["convite"] == "link" and d["user_id"] == novo_id
        url, headers, corpo = chamadas[0]
        assert url == "https://fn/os-convidar" and headers["Authorization"] == "Bearer admin"
        assert corpo == {"email": "pessoa@fora", "schema": "os_homolog", "modo": "link", "redirect_to": "https://front/definir-senha", "nome": "Pessoa"}
        with psycopg.connect(URL) as conn:
            aud = conn.execute("select depois::text from os_homolog.auditoria where entidade = 'usuario' and entidade_id = %s", (novo_id,)).fetchone()[0]
        assert "convite" in aud and "https://convite" not in aud  # o link nunca vai para a auditoria
        # link novo para quem ja tem login (convite expirado ou senha esquecida)
        r = c.post(f"/os/admin/usuarios/{novo_id}/link-acesso", json={})
        assert r.status_code == 200 and r.json()["link_convite"] == "https://convite/abc"
        assert chamadas[-1][2]["reenviar"] is True and chamadas[-1][2]["email"] == "pessoa@fora"
        assert como("supervisor").post(f"/os/admin/usuarios/{novo_id}/link-acesso", json={}).status_code == 403
        c = como("admin")
        # servico de convite fora do ar: erro claro, nada gravado
        monkeypatch.setattr(admin.httpx, "post", lambda *a, **k: _httpx.Response(404, json={}))
        r = c.post("/os/admin/usuarios", json={"email": "outra@fora", "perfil": "cotacao"})
        assert r.status_code == 503 and "nao publicado" in r.json()["detail"]
    finally:
        app.app.state.cfg = cfg_antes


def _planilha_base():
    from datetime import datetime
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "BASE"
    ws.append(["VENDEDOR", "NUMERO DE REFERENCIA", "NUMERO DO EVENTO", "CODITEM", "UF VALE", "DATA", "DESCRIÇÃO DO CLIENTE",
               "QUANTIDADE", "UNID MED", "FORNECEDOR", "PREÇO DE COMPRA UNITÁRIO AJUSTADO", "IPI %", "FRETE GERAL %",
               "MARGEM FINAL", "PREÇO VENDA S/DIFAL", "CONCATENAR", "STATUS", "RESPOSTA PROCV"])
    d = datetime(2026, 6, 2)
    ws.append(["A", "SEV900001", 900001, "13900001", "MG", d, "PECA CONHECIDA", 2, "PC", "Fornecedor Carga Um/BAWEX", 100, 3.25, 10, 9.99, 150.5, "", "NÃO LOCALIZADO", ""])
    ws.append(["A", "SEV900002", 900002, None, "MG", d, "VALVULA ESFERA; DIAMETRO: 2POL; MATERIAL: INOX; CONEXAO: NPT", 1, "PC", "DECLINAR", 0, 0, 0, "Aguardando ...", 0, "", "NÃO LOCALIZADO", ""])
    ws.append(["A", "SEV900003", 900003, 13999999, "SP", d, "PECA NOVA DA BASE", 1, "PC", "https://loja.com/x?y=1", 50, 0, 0, 8, 60, "", "NÃO LOCALIZADO", ""])
    ws.append(["A", "SEV900004", 900004, None, "SP", d, "ITEM", 1, "PC", "Fornecedor Carga Um", 10, 0, 0, 8, 12, "", "NÃO LOCALIZADO", ""])
    pv = wb.create_sheet("COD E PV")
    pv.append(["OBSERVACAO_CORRIGIDA", "STATUS", "OBS_ORIGINAL"])
    pv.append(["SEV90000113900001", "GANHEI - PV 7001", "SEV900001 - 13900001"])
    pv.append(["SEV90000413888888", "GANHEI - PV 7002", "SEV900004"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_40_carga_da_base_da_seven(como):
    arq = {"arquivo": ("BASE.xlsx", _planilha_base(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}
    assert como("supervisor").post("/os/admin/importar-base", files=arq).status_code == 403
    assert como("cotacao").post("/os/admin/importar-base", files=arq).status_code == 403
    c = como("suporte")
    r = c.post("/os/admin/importar-base", files={"arquivo": ("x.csv", b"a,b", "text/csv")})
    assert r.status_code == 400
    r = c.post("/os/admin/importar-base", files=arq)
    assert r.status_code == 200, r.text
    d = r.json()
    assert "preco" not in str(set(d)) or set(d) >= {"com_preco_compra"}  # so contagens
    assert d["linhas"] == 4 and d["ganhas"] == 2 and d["declinadas"] == 1 and d["com_preco_compra"] == 3
    assert d["sem_produto"] == 0  # 900004 ganhou o codigo pela aba PV
    # recarregar nao duplica
    d2 = c.post("/os/admin/importar-base", files=arq).json()
    assert d2["substituidas"] == 4 and d2["produtos_novos"] == 0 and d2["fornecedores_novos"] == 0
    with psycopg.connect(URL) as conn:
        q = lambda s, *a: conn.execute(s, a).fetchall()
        assert q("select frete from os_homolog.historico_importado where codigo = '13900001'")[0][0] == 10  # 10% de R$ 100
        h = q("select codigo, status, preco_compra, linha_original->>'_pedido_venda' from os_homolog.historico_importado where origem = 'base_seven' order by codigo nulls last")
        assert ("13900001", "ganha", 100, "7001") in [(a, b, float(c) if c else None, e) for a, b, c, e in h]
        assert len(h) == 4
        nomes = {n for (n,) in q("select nome from os_homolog.fornecedores")}
        assert {"FORNECEDOR CARGA UM", "BAWEX"} <= nomes and not any("HTTP" in n or "LOJA" in n for n in nomes)
        assert q("select count(*) from os_homolog.produto_codigos where codigo = '13999999'")[0][0] == 1
        assert q("select count(*) from os_homolog.auditoria where entidade = 'historico_importado'")[0][0] >= 2
        pid = q("select produto_id from os_homolog.produto_codigos where codigo = '13900001'")[0][0]
        item_id = q("select id from os_homolog.itens where produto_id = %s limit 1", pid)[0][0]
    # ultimo preco do fornecedor e cotacoes ganhas tambem pela base; ficha mostra evento, quantidade, PV e margem final
    vinc = {v["nome"]: v for v in como("admin").get(f"/os/produtos/{pid}/fornecedores").json()["vinculados"]}
    assert vinc["FORNECEDOR CARGA UM"]["ultimo_preco"] == 100 and vinc["FORNECEDOR CARGA UM"]["ganhas"] >= 1
    base = [h for h in como("admin").get(f"/os/itens/{item_id}").json()["historico_importado"] if h["evento"] == "900001"][0]
    assert base["pedido_venda"] == "7001" and base["quantidade"] == 2 and base["valores"]["margem_final"] == 9.99
    assert "margem_pct" not in base["valores"] and base["valores"]["frete"] == 10
    sup = [h for h in como("suporte").get(f"/os/itens/{item_id}").json()["historico_importado"] if h["evento"] == "900001"][0]
    assert sup["valores"] == {}  # suporte nao ve valores
    with psycopg.connect(URL) as conn:
        conn.execute("delete from os_homolog.historico_importado where origem = 'base_seven'")
