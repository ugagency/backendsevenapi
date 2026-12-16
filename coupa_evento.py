"""Decisoes da Fase 2 (detalhar evento) que dao para testar sem navegador."""
import re


def pagina_e_do_evento(titulo_pagina, evento) -> bool:
    """O titulo da pagina do evento traz 'Evento n°325741'. Se bate com o evento pedido, a sessao do
    Coupa esta viva: a falta de itens e do evento (em geral encerrado durante a rodada), nao do login."""
    numeros = re.findall(r"\d+", titulo_pagina or "")
    return str(evento).strip() in numeros


def linha_detalhada(linha) -> bool:
    """True se a linha da planilha tem titulo ou descricao (mesmo criterio da retomada)."""
    titulo = linha[1] if len(linha) > 1 else None
    descricao = linha[4] if len(linha) > 4 else None
    return titulo not in (None, "") or descricao not in (None, "")
