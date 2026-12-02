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

    def falso(sistema, usuario, web=False, max_resultados=8):
        enviado["u"] = usuario
        return {"texto": f'{{"produto_id": {alvo[0]}, "confianca": "alta", "motivo": "Mesmo fabricante e referencia."}}', "fontes": []}
    monkeypatch.setattr(buscas.ia, "chamar", falso)
    c = como("admin")
    d = c.post(f"/os/conferencia/{novo}/sugestao-ia").json()
    assert d["sugestao"]["id"] == alvo[0] and d["confianca"] == "alta" and f"id {alvo[0]}:" in enviado["u"]

    monkeypatch.setattr(buscas.ia, "chamar", lambda *a, **k: {"texto": '{"produto_id": 123456789}', "fontes": []})
    assert c.post(f"/os/conferencia/{novo}/sugestao-ia").json()["sugestao"] is None  # id fora da lista e ignorado
    assert como("suporte").post(f"/os/conferencia/{novo}/sugestao-ia").status_code == 403
