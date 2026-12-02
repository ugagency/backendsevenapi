"""Dias uteis no Brasil: fins de semana e feriados nacionais (mais Carnaval e Corpus Christi, em que o comercio
costuma parar). Usado na data limite de retorno dos pedidos de cotacao."""
from datetime import date, timedelta
from functools import lru_cache
from typing import Optional


def pascoa(ano: int) -> date:
    """Domingo de Pascoa (algoritmo de Meeus/Jones/Butcher, calendario gregoriano)."""
    a, b, c = ano % 19, ano // 100, ano % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mes = (h + l - 7 * m + 114) // 31
    dia = ((h + l - 7 * m + 114) % 31) + 1
    return date(ano, mes, dia)


@lru_cache(maxsize=32)
def feriados(ano: int) -> frozenset:
    fixos = [(1, 1), (4, 21), (5, 1), (9, 7), (10, 12), (11, 2), (11, 15), (11, 20), (12, 25)]
    p = pascoa(ano)
    moveis = [p - timedelta(days=48), p - timedelta(days=47),  # Carnaval (segunda e terca)
              p - timedelta(days=2),                          # Sexta-feira Santa
              p + timedelta(days=60)]                         # Corpus Christi
    return frozenset([date(ano, m, d) for m, d in fixos] + moveis)


def dia_util(d: date) -> bool:
    return d.weekday() < 5 and d not in feriados(d.year)


def dia_util_anterior(d: date) -> date:
    x = d - timedelta(days=1)
    while not dia_util(x):
        x -= timedelta(days=1)
    return x


def limite_retorno(prazo: Optional[date], hoje: Optional[date] = None) -> Optional[date]:
    """Data que vai no e-mail: o dia util anterior ao termino do evento. None quando ja passou (pedir o mais breve)."""
    if not prazo:
        return None
    hoje = hoje or date.today()
    limite = dia_util_anterior(prazo)
    return limite if limite >= hoje else None
