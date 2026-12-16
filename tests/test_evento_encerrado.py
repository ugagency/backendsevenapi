"""Roda a Fase 2 e a Fase 3 de verdade com um navegador falso (modo retomada, sem Fase 1)."""
import os, sys
from unittest.mock import MagicMock, patch
import pytest
from openpyxl import Workbook
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ.setdefault("SUPABASE_URL", "http://localhost")
os.environ.setdefault("SUPABASE_KEY", "x")
with patch("supabase.create_client", return_value=MagicMock()):
    import main_api
from coupa_evento import linha_detalhada, pagina_e_do_evento


class Navegador(MagicMock):
    pass


def rodar(tmp_path, eventos, encerrados, titulo=None):
    destino = tmp_path / "parcial.xlsx"
    wb = Workbook(); ws = wb.active; ws.title = "Eventos"; ws.append(main_api.CABECALHO_PLANILHA)
    for e in eventos:
        ws.append([e, "", "", "18/12/2026", "", "", "", "", "", ""])
    wb.save(destino)
    d = Navegador(); est = {"ev": ""}
    def get(url):
        est["ev"] = url.split("/")[-2] if "external_responses" in url else ""
        d.title = (titulo or "Lance spot da req. n°1 - Evento n°{}").format(est["ev"])
    d.get.side_effect = get
    d.current_url = "https://vale.coupahost.com/x"; d.page_source = ""
    el = MagicMock(); el.text = "13558994 || ITEM"; el.get_attribute.return_value = None; el.is_displayed.return_value = False
    d.find_elements.side_effect = lambda by, sel: [] if est["ev"] == "" or est["ev"] in encerrados else [el]
    from selenium.common.exceptions import NoSuchElementException
    def um(by, sel):
        if est["ev"] in encerrados and "xpand" in sel:
            raise NoSuchElementException()
        return el
    d.find_element.side_effect = um; el.find_element.return_value = el
    d.execute_script.side_effect = lambda js, *a: (0 if est["ev"] in encerrados else 1) if "length" in js else None
    class Espera:
        def __init__(self, drv, t): pass
        def until(self, cond):
            r = cond(d)
            if not r: raise main_api.TimeoutException() if hasattr(main_api, "TimeoutException") else Exception()
            return r
    banco = MagicMock(); saida = []
    conta = {"id": "t", "nome": "T", "usuario": "u", "senha": "s", "user": "u", "pass": "s"}
    with patch.object(main_api.webdriver, "Chrome", return_value=d), patch.object(main_api, "WebDriverWait", Espera), \
         patch.object(main_api.time, "sleep"), patch.object(main_api, "supabase_admin", banco), \
         patch.object(main_api, "coletar_descricoes", return_value=("DESCRICAO", ["x"])), \
         patch.object(main_api, "obter_marcas_em_lote", side_effect=lambda l: ["M"] * len(l)), \
         patch.object(main_api.tempfile, "gettempdir", return_value=str(tmp_path)):
        res = main_api.executar_robo_selenium("151226", "parcial.xlsx", "t", True, saida, False, conta, str(destino))
    up = banco.table.return_value.upsert
    return res, saida, (up.call_args[0][0] if up.called else [])


def test_encerrados_em_sequencia_nao_derrubam_a_conta(tmp_path):
    evs = ["100001", "325741", "325742", "325743", "325744", "100002"]
    res, saida, banco = rodar(tmp_path, evs, {"325741", "325742", "325743", "325744"})
    assert res == "ok"
    assert [r[0] for r in saida] == ["100001", "100002"]
    assert [b["numero_evento"] for b in banco] == ["100001", "100002"]


def test_sessao_perdida_continua_parando(tmp_path):
    evs = ["100001", "2", "3", "4", "100002"]
    res, _, banco = rodar(tmp_path, evs, {"2", "3", "4"}, titulo="Coupa: Entrar")
    assert res.startswith("erro_fase2") and banco == []


def test_nenhum_evento_lido_nao_termina_ok(tmp_path):
    res, _, banco = rodar(tmp_path, ["5001", "5002"], {"5001", "5002"})
    assert res.startswith("erro_fase2") and banco == []


def test_regras():
    assert pagina_e_do_evento("Lance spot da req. n°263871 - Evento n°325741", 325741)
    assert not pagina_e_do_evento("Coupa: Entrar", "325741")
    assert not linha_detalhada(("1", "", "", "x", None)) and linha_detalhada(("1", "", "", "x", "N/A"))
