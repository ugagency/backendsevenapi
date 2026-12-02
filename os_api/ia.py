"""Chamadas diretas ao modelo (OpenRouter) para a busca de fornecedor na internet e a sugestao de produto na
conferencia. Regra fixa: nenhum preco (compra, venda, IPI, frete, margem) entra em mensagem para o modelo.

Variaveis: OS_OPENROUTER_KEY (obrigatoria para usar), OS_IA_MODELO (padrao abaixo), OS_IA_TIMEOUT (segundos)."""
import json
import os
import re
from typing import Optional

import httpx

URL = "https://openrouter.ai/api/v1/chat/completions"
MODELO_PADRAO = "openai/gpt-6-luna"


class IAIndisponivel(Exception):
    pass


def configurada() -> bool:
    return bool(os.getenv("OS_OPENROUTER_KEY"))


def chamar(sistema: str, usuario: str, web: bool = False, max_resultados: int = 8, timeout: Optional[float] = None) -> dict:
    """Devolve {"texto": str, "fontes": [{"url", "titulo"}]}. Levanta IAIndisponivel em qualquer falha."""
    chave = os.getenv("OS_OPENROUTER_KEY")
    if not chave:
        raise IAIndisponivel("A IA nao esta configurada neste ambiente (falta OS_OPENROUTER_KEY).")
    corpo = {"model": os.getenv("OS_IA_MODELO", MODELO_PADRAO),
             "messages": [{"role": "system", "content": sistema}, {"role": "user", "content": usuario}],
             "temperature": 0.1}
    if web:
        corpo["plugins"] = [{"id": "web", "max_results": max_resultados}]
    try:
        resp = httpx.post(URL, json=corpo, timeout=timeout or float(os.getenv("OS_IA_TIMEOUT", "50")),
                          headers={"Authorization": f"Bearer {chave}", "X-Title": "Seven OS"})
        resp.raise_for_status()
        msg = resp.json()["choices"][0]["message"]
    except (httpx.HTTPError, ValueError, KeyError, IndexError) as e:
        raise IAIndisponivel(f"Falha ao consultar a IA: {type(e).__name__}.") from e
    fontes = []
    for a in msg.get("annotations") or []:
        c = a.get("url_citation") or (a if a.get("url") else None)
        if c and c.get("url"):
            fontes.append({"url": c["url"], "titulo": c.get("title") or ""})
    return {"texto": msg.get("content") or "", "fontes": fontes}


def extrair_json(texto: str) -> Optional[dict]:
    """O modelo as vezes cerca o JSON com texto ou ```; pega o primeiro objeto que der para ler."""
    t = re.sub(r"```(?:json)?", "", texto or "")
    ini = t.find("{")
    while ini >= 0:
        prof = 0
        for i in range(ini, len(t)):
            if t[i] == "{":
                prof += 1
            elif t[i] == "}":
                prof -= 1
                if prof == 0:
                    try:
                        return json.loads(t[ini:i + 1])
                    except ValueError:
                        break
        ini = t.find("{", ini + 1)
    return None
