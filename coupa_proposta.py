"""Detecta se o evento exige anexo de resposta a proposta tecnica e/ou comercial.

Na pagina /quotes/external_responses/{evento}/edit, a secao "Anexos"
(#edit_quote_attachments_section) tem um bloco por anexo do comprador. A coluna da
direita traz um <h3> "Resposta a Proposta Tecnica" / "Resposta a Proposta Comercial".
O Coupa marca campo obrigatorio com <span class="required">*</span> dentro do rotulo
(mesmo padrao de "Nome", "Preco da proposta" e "Moeda" na mesma pagina).

Le o HTML (driver.page_source), sem depender de navegador: da para testar offline.
"""
import re
import unicodedata

NAO_VERIFICADO = "Nao verificado"
NENHUMA = "Nenhuma"

_RE_H3 = re.compile(r"<h3\b[^>]*>(.*?)</h3>", re.S | re.I)
_RE_TAG = re.compile(r"<[^>]+>")
_RE_REQUIRED = re.compile(r'class="[^"]*\brequired\b|aria-required="true"', re.I)


def _norm(txt: str) -> str:
    txt = unicodedata.normalize("NFD", txt)
    txt = "".join(c for c in txt if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", txt).strip().lower()


def _secao_anexos(html: str):
    ini = html.find('id="edit_quote_attachments_section"')
    if ini < 0:
        return None
    fim = html.find('class="web_form_header"', ini)
    return html[ini: fim if fim > 0 else len(html)]


def detectar_propostas(html: str) -> dict:
    """Devolve {"tecnica": bool|None, "comercial": bool|None, "trechos": [...]}.
    False = o campo existe sem asterisco ou nao existe no evento.
    None  = nao deu para ler a secao de anexos (pagina incompleta)."""
    if not html or "external_responses_edit_page" not in html:
        return {"tecnica": None, "comercial": None, "trechos": []}
    secao = _secao_anexos(html)
    if secao is None:
        # Pagina de edicao carregada, mas sem nenhum anexo pedido pelo comprador.
        return {"tecnica": False, "comercial": False, "trechos": []}

    res = {"tecnica": False, "comercial": False, "trechos": []}
    for m in _RE_H3.finditer(secao):
        bruto = m.group(1)
        texto = _norm(_RE_TAG.sub(" ", bruto))
        for chave in ("tecnica", "comercial"):
            if re.search(rf"resposta (a |à )?proposta {chave}", texto):
                obrig = bool(_RE_REQUIRED.search(bruto)) or "*" in texto
                res[chave] = res[chave] or obrig
                res["trechos"].append(re.sub(r"\s+", " ", bruto).strip()[:200])
    return res


def rotulo_proposta(det: dict) -> str:
    """Valor da coluna 'Proposta obrigatoria'."""
    t, c = det.get("tecnica"), det.get("comercial")
    if t is None or c is None:
        return NAO_VERIFICADO
    if t and c:
        return "Tecnica e Comercial"
    if t:
        return "Tecnica"
    if c:
        return "Comercial"
    return NENHUMA
