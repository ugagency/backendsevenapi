"""Spec 07: painel. Cada indicador leva a lista por tras do numero (link para a fila filtrada)."""
import re
from datetime import date, timedelta
from typing import List, Optional

from fastapi import APIRouter, Depends, HTTPException, Query

from . import db
from .acesso import UsuarioOS, exigir
from .fila import DIAS_SEM_GANHO_PADRAO, DIAS_SEM_GANHO_SQL
from .comum import lista, num, pode, um
from .datas import dia_util
from .distribuicao import nome_grupo
from .validacao import METAS_TV_PADRAO


def now_utc():
    from datetime import datetime, timezone
    return datetime.now(timezone.utc)

MIN_RESULTADOS_PADRAO = 20  # ate a Seven definir (pendencia da Spec 07)


def calcular_painel(conn, u: UsuarioOS, dias: int, conta: Optional[int]):
    contas = [conta] if conta else list(u.contas)
    ab = "i.contas && %(c)s::bigint[] and i.andamento in ('a_cotar','em_cotacao') and (i.prazo is null or i.prazo >= current_date)"
    p = {"c": contas, "d": dias}
    ind = []

    serie = lista(conn, """select (capturado_em at time zone 'America/Sao_Paulo')::date dia, count(*) linhas from linhas_evento
                           where conta_id = any(%(c)s) and capturado_em >= now() - make_interval(days => %(d)s) group by 1 order by 1""", p)
    ultima = um(conn, "select max(capturado_em) em from linhas_evento where conta_id = any(%(c)s)", p)["em"]
    falhas = um(conn, "select count(*) n from execucoes where situacao = 'falha' and iniciada_em >= now() - make_interval(days => %(d)s)", p)["n"]
    ind.append({"chave": "capturados", "titulo": "Itens capturados por dia", "valor": sum(s["linhas"] for s in serie),
                "detalhe": f"em {len(serie)} dias com captura", "serie": serie, "ultima_captura": ultima, "falhas": falhas,
                "link": "/os/captura"})

    pref = lista(conn, """select coalesce(p.prefixo, 'sem codigo') prefixo, count(*) linhas,
                          round(100.0 * count(*) filter (where p.nivel = 'certeza') / count(*), 1) pct_certeza
                          from linhas_evento l join linha_produto lp on lp.linha_id = l.id join produtos p on p.id = lp.produto_id
                          where l.conta_id = any(%(c)s) and l.capturado_em >= now() - make_interval(days => %(d)s)
                          group by 1 order by 2 desc limit 8""", p)
    tot = sum(x["linhas"] for x in pref)
    ind.append({"chave": "identificacao", "titulo": "Identificação por prefixo",
                "valor": round(sum(x["linhas"] * float(x["pct_certeza"]) for x in pref) / tot, 1) if tot else None,
                "unidade": "% em Certeza", "tabela": [{**x, "pct_certeza": num(x["pct_certeza"])} for x in pref],
                "link": "/os/conferencia", "disponivel": bool(tot), "motivo": None if tot else "Sem captura no período."})

    abas = {x["aba"]: x["n"] for x in lista(conn, f"select i.aba, count(*) n from itens i where {ab} group by 1", p)}
    ind.append({"chave": "estados", "titulo": "Itens por estado", "valor": sum(abas.values()), "abas": abas, "link": "/os"})

    n48 = um(conn, f"select count(*) n from itens i where {ab} and i.prazo <= current_date + 2", p)["n"]
    ind.append({"chave": "encerra_48h", "titulo": "Encerra nas próximas 48h", "valor": n48, "link": "/os?prazo=48h"})

    marcas = lista(conn, f"""select p.fabricante marca, count(*) itens from itens i join produtos p on p.id = i.produto_id
                             where {ab} and p.fabricante is not null
                               and not exists (select 1 from marcas m join fornecedor_marcas fm on fm.marca_id = m.id where m.nome = upper(p.fabricante))
                               and not exists (select 1 from produto_fornecedores pf where pf.produto_id = p.id)
                             group by 1 having count(*) >= 2 order by 2 desc limit 15""", p)
    ind.append({"chave": "marcas_sem_fornecedor", "titulo": "Marcas sem fornecedor", "valor": len(marcas), "tabela": marcas,
                "detalhe": "marcas com 2 ou mais itens abertos e nenhum fornecedor", "link": "/os?sem_fornecedor=1"})

    dec = um(conn, """select count(*) filter (where i.andamento = 'declinada') declinados, count(*) total from itens i
                      where i.contas && %(c)s::bigint[] and i.capturado_em >= now() - make_interval(days => %(d)s)""", p)
    ind.append({"chave": "declinio", "titulo": "Taxa de declínio",
                "valor": round(100.0 * dec["declinados"] / dec["total"], 1) if dec["total"] else None, "unidade": "%",
                "detalhe": f"{dec['declinados']} de {dec['total']} itens capturados no período.",
                "link": "/os?situacao=todos&andamento=declinada", "disponivel": bool(dec["total"])})

    motivos = lista(conn, """select coalesce(d.categoria, 'Sem categoria (antes da lista)') motivo, count(*) itens
                             from declinados d join itens i on i.id = d.item_id
                             where i.contas && %(c)s::bigint[] and d.em >= now() - make_interval(days => %(d)s)
                             group by 1 order by 2 desc""", p)
    ind.append({"chave": "declinio_motivos", "titulo": "Declínios por motivo", "valor": sum(x["itens"] for x in motivos),
                "tabela": motivos, "detalhe": "itens declinados no período, pelo motivo escolhido",
                "link": "/os?situacao=todos&andamento=declinada", "disponivel": bool(motivos),
                "motivo": None if motivos else "Nenhum declínio no período."})

    real = "|| coalesce(' (' || nullif(us.nome_real, '') || ')', '')" if u.perfil == "administrador" else ""
    por_pessoa = lista(conn, f"""select coalesce(nullif(us.nome, ''), us.email, 'Sem responsável') {real} pessoa,
                                    count(*) itens, count(*) filter (where i.andamento = 'em_cotacao') em_cotacao
                                 from itens i left join usuarios us on us.user_id = i.responsavel_id
                                 where {ab} group by 1 order by 2 desc""", p)
    ind.append({"chave": "por_responsavel", "titulo": "Itens abertos por responsável", "valor": sum(x["itens"] for x in por_pessoa),
                "tabela": por_pessoa, "link": "/os"})

    if pode(u, "valor_aberto.ver"):
        # mesma regra da fila: ultima venda no Seven OS ou, sem ela, na base historica da Seven
        v = um(conn, f"""select sum(i.quantidade_total * coalesce(uv.preco_venda, hv.preco_venda)) valor,
                                count(*) filter (where coalesce(uv.preco_venda, hv.preco_venda) is not null) com, count(*) total
                         from itens i left join lateral (
                           select cv.preco_venda from cotacoes c join cotacao_valores cv on cv.cotacao_id = c.id join itens ix on ix.id = c.item_id
                           where ix.produto_id = i.produto_id and cv.preco_venda is not null and c.situacao <> 'substituida'
                           order by c.criada_em desc limit 1) uv on true
                         left join lateral (
                           select h.preco_venda from historico_importado h where h.produto_id = i.produto_id and h.preco_venda is not null
                           order by h.data_ref desc nulls last limit 1) hv on true where {ab}""", p)
        ind.append({"chave": "valor_aberto", "titulo": "Valor em aberto", "valor": num(v["valor"]), "unidade": "R$", "restrito": True,
                    "detalhe": f"{v['com']} de {v['total']} itens abertos têm preço de venda anterior (Seven OS ou base da Seven)", "link": "/os?ordem=valor",
                    "disponivel": v["com"] > 0, "motivo": None if v["com"] else "Nenhum item aberto tem preço de venda registrado ainda."})
    if pode(u, "margem.ver"):
        m = um(conn, """select count(*) n, avg((cv.preco_venda - (cv.preco_compra * (1 + coalesce(cv.ipi, 0) / 100) + coalesce(cv.frete, 0))) / cv.preco_venda * 100) media
                        from cotacoes c join cotacao_valores cv on cv.cotacao_id = c.id join itens i on i.id = c.item_id
                        where c.situacao in ('pronta','enviada') and cv.preco_venda > 0 and cv.preco_compra > 0 and i.contas && %(c)s::bigint[]
                          and c.criada_em >= now() - make_interval(days => %(d)s)""", p)
        ind.append({"chave": "margem", "titulo": "Margem praticada", "valor": round(float(m["media"]), 1) if m["media"] is not None else None,
                    "unidade": "%", "restrito": True, "detalhe": f"média de {m['n']} cotações no período",
                    "disponivel": m["n"] > 0, "motivo": None if m["n"] else "Sem cotação com compra e venda no período."})
        d = lista(conn, """select a.tipo, count(*) n from alertas_preco a join cotacoes c on c.id = a.cotacao_id join itens i on i.id = c.item_id
                           where a.situacao = 'aberto' and c.situacao <> 'substituida' and i.contas && %(c)s::bigint[] group by 1""", p)
        ind.append({"chave": "divergencias", "titulo": "Divergências abertas", "valor": sum(x["n"] for x in d), "restrito": True,
                    "tabela": d, "link": "/os?situacao=todos&andamento=em_cotacao"})
        minimo = um(conn, "select valor from parametros where chave = 'painel.min_resultados'")
        minimo = int(minimo["valor"]) if minimo else MIN_RESULTADOS_PADRAO
        # O Coupa so avisa ganho: a base sao os itens cotados cujo evento encerrou ha mais de N dias (sem pedido ate la
        # conta como nao ganho) e os ganhos ja registrados. Cotacao recente sem pedido ainda nao entra na conta.
        rs = um(conn, f"""select count(*) n, count(*) filter (where i.andamento = 'ganha') ganhas, max({DIAS_SEM_GANHO_SQL}) dias
                          from itens i where i.contas && %(c)s::bigint[] and i.andamento in ('enviada', 'ganha', 'perdida')
                            and (i.andamento = 'ganha' or i.prazo < current_date - {DIAS_SEM_GANHO_SQL})""", p)
        dias = rs["dias"] or DIAS_SEM_GANHO_PADRAO
        ok = rs["n"] >= minimo
        ind.append({"chave": "vitoria", "titulo": "Taxa de vitória", "valor": round(100.0 * rs["ganhas"] / rs["n"], 1) if ok else None,
                    "unidade": "%", "restrito": True,
                    "detalhe": f"{rs['ganhas']} ganhas em {rs['n']} enviadas ao Coupa (sem pedido {dias} dias depois do encerramento conta como perdida)",
                    "disponivel": ok, "motivo": None if ok else f"Há {rs['n']} cotação(ões) com resultado conhecido e o mínimo é {minimo}."})
    for i in ind:
        i.setdefault("disponivel", True)
    return ind


APRESENTADO = "Preço apresentado ao cliente"
EM_ANDAMENTO = "Ainda não cotado"


def calcular_desempenho(conn, u: UsuarioOS, mes: date, pessoas: list, conta: Optional[int], pessoas_hist: Optional[list] = None) -> dict:
    """O mesmo quadro do Power BI da Seven ("Desempenho VALE"), pelo prazo do evento no mes:
    linhas a trabalhar, linhas apresentadas ao cliente (enviadas ao Coupa, ganhas ou perdidas), media por dia util,
    percentual apresentado, total orcado (venda x quantidade das apresentadas) e as linhas por status/motivo."""
    ini = mes.replace(day=1)
    fim = (ini + timedelta(days=32)).replace(day=1)
    contas = [conta] if conta else list(u.contas)
    cond = ["i.contas && %(c)s::bigint[]", "i.prazo >= %(ini)s", "i.prazo < %(fim)s"]
    p = {"c": contas, "ini": ini, "fim": fim, "pessoas": pessoas}
    if pessoas:
        cond.append("i.responsavel_id = any(%(pessoas)s::uuid[])")
    w = " and ".join(cond)
    t = um(conn, f"""
      select count(*) linhas, count(*) filter (where i.andamento in ('enviada','ganha','perdida')) apresentadas,
             sum(i.quantidade_total * v.preco_venda) filter (where i.andamento in ('enviada','ganha','perdida')) orcado
      from itens i
      left join lateral (select cv.preco_venda from cotacoes c join cotacao_valores cv on cv.cotacao_id = c.id
                         where c.item_id = i.id and c.situacao = 'enviada' order by c.versao desc limit 1) v on true
      where {w}""", p)
    st = lista(conn, f"""
      select case when i.andamento in ('enviada','ganha','perdida') then %(apr)s
                  when i.andamento = 'declinada' then coalesce(nullif(d.categoria, ''), 'Declinada sem motivo da lista')
                  else %(and)s end status, count(*) linhas
      from itens i
      left join lateral (select categoria from declinados x where x.item_id = i.id order by x.em desc limit 1) d on true
      where {w} group by 1 order by 2 desc""", {**p, "apr": APRESENTADO, "and": EM_ANDAMENTO})
    hoje = date.today()
    ultimo = min(fim - timedelta(days=1), hoje) if ini <= hoje else None
    uteis = sum(1 for k in range(((ultimo - ini).days + 1) if ultimo else 0) if dia_util(ini + timedelta(days=k)))
    linhas, apr = t["linhas"] or 0, t["apresentadas"] or 0
    res = {"mes": ini.strftime("%Y-%m"), "linhas": linhas, "apresentadas": apr, "dias_uteis": uteis,
           "media_dia": round(apr / uteis, 2) if uteis else None,
           "pct_apresentado": round(100.0 * apr / linhas, 2) if linhas else None, "status": st,
           "base": "prazo do evento no mês" + (", só os itens das pessoas escolhidas" if pessoas else "")}
    if pode(u, "venda.ver"):
        res["total_orcado"] = num(t["orcado"]) or 0.0
    # Mes em que a equipe ainda nao trabalhava no Seven OS (nada apresentado nem declinado aqui): vale o historico do
    # Power BI da Seven, se houver. Pessoa do historico = nome do vendedor no Power BI (ex.: DUDA), escolhida como "hist:NOME".
    trabalhado = apr or any(x["status"] not in (APRESENTADO, EM_ANDAMENTO) for x in st)
    hist_pessoas = [x["pessoa"] for x in lista(conn, "select distinct pessoa from desempenho_historico where mes = %s order by 1", (ini,))]
    if hist_pessoas and not trabalhado:
        nomes = [x[5:] for x in pessoas_hist] if pessoas_hist else hist_pessoas
        hs = lista(conn, """select status, sum(linhas)::int linhas from desempenho_historico
                            where mes = %s and pessoa = any(%s) group by 1 order by 2 desc""", (ini, nomes))
        orc = um(conn, "select sum(orcado) v, min(fonte) fonte from desempenho_historico_orcado where mes = %s and pessoa = any(%s)", (ini, nomes))
        linhas = sum(x["linhas"] for x in hs)
        apr = sum(x["linhas"] for x in hs if x["status"] == APRESENTADO)
        res.update({"linhas": linhas, "apresentadas": apr, "status": hs,
                    "media_dia": round(apr / uteis, 2) if uteis else None,
                    "pct_apresentado": round(100.0 * apr / linhas, 2) if linhas else None,
                    "fonte": orc["fonte"] or "Power BI da Seven",
                    "base": "histórico do Power BI da Seven" + (", só as pessoas escolhidas" if pessoas_hist else "")})
        if pode(u, "venda.ver"):
            res["total_orcado"] = num(orc["v"]) or 0.0
    res["pessoas_historico"] = hist_pessoas if hist_pessoas and not trabalhado else []
    return res


def _metas_tv(conn) -> dict:
    r = um(conn, "select valor from parametros where chave = 'tv.metas'")
    return {**METAS_TV_PADRAO, **((r or {}).get("valor") or {})}


def calcular_tv(conn, u: UsuarioOS, conta: Optional[int]) -> dict:
    """Tudo o que o modo TV mostra, numa chamada: o quadro do mes (como o Power BI), o dia de hoje,
    os numeros de cada cotador (para os slides que passam entre eles) e os alertas pelas metas do Admin."""
    agora = um(conn, "select now() at time zone 'America/Sao_Paulo' t")["t"]
    hoje_ = agora.date()
    mes = hoje_.replace(day=1)
    equipe = calcular_desempenho(conn, u, mes, [], conta)
    contas = [conta] if conta else list(u.contas)
    p = {"c": contas, "ini": mes, "fim": (mes + timedelta(days=32)).replace(day=1), "hoje": hoje_}
    APR = "('enviada','ganha','perdida')"
    pessoas = lista(conn, f"""
      with mes as (
        select i.responsavel_id uid, count(*) linhas,
               count(*) filter (where i.andamento in {APR}) apresentadas,
               count(*) filter (where i.andamento = 'declinada') declinadas
        from itens i where i.contas && %(c)s::bigint[] and i.prazo >= %(ini)s and i.prazo < %(fim)s
          and i.responsavel_id is not null group by 1),
      aberto as (
        select i.responsavel_id uid, count(*) abertos, count(*) filter (where i.prazo = %(hoje)s) encerra_hoje
        from itens i where i.contas && %(c)s::bigint[] and i.andamento in ('a_cotar','em_cotacao')
          and (i.prazo is null or i.prazo >= %(hoje)s) and i.responsavel_id is not null group by 1),
      dia as (
        select a.por uid, count(distinct a.item_id) filter (where a.para = 'enviada') apresentadas_hoje,
               count(distinct a.item_id) filter (where a.para = 'declinada') declinadas_hoje
        from item_andamento a join itens i on i.id = a.item_id
        where i.contas && %(c)s::bigint[] and (a.em at time zone 'America/Sao_Paulo')::date = %(hoje)s and a.por is not null
        group by 1)
      select u.user_id::text user_id, coalesce(nullif(u.nome, ''), u.email) nome,
             coalesce(m.linhas, 0) linhas, coalesce(m.apresentadas, 0) apresentadas, coalesce(m.declinadas, 0) declinadas,
             coalesce(a.abertos, 0) abertos, coalesce(a.encerra_hoje, 0) encerra_hoje,
             coalesce(d.apresentadas_hoje, 0) apresentadas_hoje, coalesce(d.declinadas_hoje, 0) declinadas_hoje
      from usuarios u left join mes m on m.uid = u.user_id left join aberto a on a.uid = u.user_id left join dia d on d.uid = u.user_id
      where u.ativo and (m.uid is not null or a.uid is not null or d.uid is not null)
      order by coalesce(m.apresentadas, 0) desc, 2""", p)
    uteis = equipe["dias_uteis"]
    for x in pessoas:
        x["pct_apresentado"] = round(100.0 * x["apresentadas"] / x["linhas"], 2) if x["linhas"] else None
        x["media_dia"] = round(x["apresentadas"] / uteis, 2) if uteis else None
    d = um(conn, f"""select
        (select count(*) from linhas_evento where conta_id = any(%(c)s) and (capturado_em at time zone 'America/Sao_Paulo')::date = %(hoje)s) capturados,
        (select max(capturado_em) from linhas_evento where conta_id = any(%(c)s)) ultima_captura,
        (select count(distinct a.item_id) from item_andamento a join itens i on i.id = a.item_id
          where i.contas && %(c)s::bigint[] and a.para = 'enviada' and (a.em at time zone 'America/Sao_Paulo')::date = %(hoje)s) apresentadas,
        (select count(*) from itens i where i.contas && %(c)s::bigint[] and i.andamento in ('a_cotar','em_cotacao') and i.prazo = %(hoje)s) encerra_hoje,
        (select count(*) from itens i where i.contas && %(c)s::bigint[] and i.andamento = 'a_cotar' and i.responsavel_id is null
           and (i.prazo is null or i.prazo >= %(hoje)s)) sem_responsavel""", p)
    metas = _metas_tv(conn)
    alertas = []
    def alerta(texto, grave=True):
        alertas.append({"texto": texto, "grave": grave})
    m = metas
    if m.get("encerra_hoje_max") is not None and d["encerra_hoje"] > m["encerra_hoje_max"]:
        alerta(f"{d['encerra_hoje']} item(ns) a cotar encerram hoje")
    if m.get("sem_responsavel_max") is not None and d["sem_responsavel"] > m["sem_responsavel_max"]:
        alerta(f"{d['sem_responsavel']} item(ns) a cotar sem responsável", grave=False)
    if m.get("pct_apresentado_min") is not None and equipe["pct_apresentado"] is not None and equipe["pct_apresentado"] < m["pct_apresentado_min"]:
        alerta(f"Apresentado ao cliente em {equipe['pct_apresentado']:.1f}%, abaixo da meta de {m['pct_apresentado_min']}%")
    if m.get("declinio_max_pct") is not None and equipe["linhas"]:
        dec = sum(s["linhas"] for s in equipe["status"] if s["status"] not in (APRESENTADO, EM_ANDAMENTO))
        pct = 100.0 * dec / equipe["linhas"]
        if pct > m["declinio_max_pct"]:
            alerta(f"Declínio em {pct:.1f}% no mês, acima do limite de {m['declinio_max_pct']}%", grave=False)
    if m.get("apresentadas_dia_pessoa_min") is not None:
        abaixo = [x["nome"] for x in pessoas if x["linhas"] and x["media_dia"] is not None and x["media_dia"] < m["apresentadas_dia_pessoa_min"]]
        if abaixo:
            alerta(f"Abaixo de {m['apresentadas_dia_pessoa_min']} apresentadas por dia útil: {', '.join(abaixo)}", grave=False)
    if m.get("apresentadas_hoje_min") is not None and agora.hour >= 16 and d["apresentadas"] < m["apresentadas_hoje_min"]:
        alerta(f"{d['apresentadas']} linha(s) apresentadas hoje, meta de {m['apresentadas_hoje_min']}")
    if m.get("minutos_sem_captura_max") is not None and dia_util(hoje_) and 7 <= agora.hour < 19 and d["ultima_captura"]:
        parado = (now_utc() - d["ultima_captura"]).total_seconds() / 60
        if parado > m["minutos_sem_captura_max"]:
            alerta(f"Robô sem capturar há {int(parado)} minutos")
    # series para os graficos do modo TV
    ids = [x["user_id"] for x in pessoas]
    serie = lista(conn, """select (a.em at time zone 'America/Sao_Paulo')::date dia, a.por::text uid, count(distinct a.item_id) n
                           from item_andamento a join itens i on i.id = a.item_id
                           where i.contas && %(c)s::bigint[] and a.para = 'enviada'
                             and (a.em at time zone 'America/Sao_Paulo')::date >= %(ini)s
                             and (a.em at time zone 'America/Sao_Paulo')::date <= %(hoje)s group by 1, 2""", p)
    por_dia, por_pessoa_dia = {}, {}
    for r in serie:
        por_dia[r["dia"]] = por_dia.get(r["dia"], 0) + r["n"]
        por_pessoa_dia.setdefault(r["uid"], {})[r["dia"]] = r["n"]
    dias_mes = [ini_d for ini_d in (mes + timedelta(days=k) for k in range((hoje_ - mes).days + 1)) if dia_util(ini_d)]
    equipe["serie_dias"] = [{"dia": x.isoformat(), "n": por_dia.get(x, 0)} for x in dias_mes]
    equipe["ganhas"] = um(conn, """select count(*) n from itens i where i.contas && %(c)s::bigint[] and i.andamento = 'ganha'
                                   and i.prazo >= %(ini)s and i.prazo < %(fim)s""", p)["n"]
    seg = hoje_ - timedelta(days=hoje_.weekday())
    semana = [seg + timedelta(days=k) for k in range(5)]
    horas = lista(conn, """select extract(hour from capturado_em at time zone 'America/Sao_Paulo')::int h, count(*) n from linhas_evento
                           where conta_id = any(%(c)s) and (capturado_em at time zone 'America/Sao_Paulo')::date = %(hoje)s group by 1""", p)
    horas_apr = lista(conn, """select extract(hour from a.em at time zone 'America/Sao_Paulo')::int h, count(distinct a.item_id) n
                               from item_andamento a join itens i on i.id = a.item_id
                               where i.contas && %(c)s::bigint[] and a.para = 'enviada'
                                 and (a.em at time zone 'America/Sao_Paulo')::date = %(hoje)s group by 1""", p)
    hc, ha = {r["h"]: r["n"] for r in horas}, {r["h"]: r["n"] for r in horas_apr}
    d["por_hora"] = [{"h": h, "capturados": hc.get(h, 0), "apresentadas": ha.get(h, 0)} for h in range(7, 19)]
    if ids:
        encerram = lista(conn, """select * from (
            select i.responsavel_id::text uid, i.id, p.nome produto, p.fabricante, i.numero_evento, i.prazo,
                   row_number() over (partition by i.responsavel_id order by i.prazo, i.id) k
            from itens i join produtos p on p.id = i.produto_id
            where i.contas && %(c)s::bigint[] and i.andamento in ('a_cotar','em_cotacao') and i.prazo >= %(hoje)s
              and i.responsavel_id = any(%(ids)s::uuid[])) x where k <= 7 order by uid, k""", {**p, "ids": ids})
        motivos = lista(conn, """select i.responsavel_id::text uid, coalesce(nullif(dc.categoria, ''), 'Sem motivo da lista') motivo, count(*) n
            from itens i left join lateral (select categoria from declinados x where x.item_id = i.id order by x.em desc limit 1) dc on true
            where i.contas && %(c)s::bigint[] and i.andamento = 'declinada' and i.prazo >= %(ini)s and i.prazo < %(fim)s
              and i.responsavel_id = any(%(ids)s::uuid[]) group by 1, 2 order by 3 desc""", {**p, "ids": ids})
        marcas_n = lista(conn, "select user_id::text uid, grupo, itens from distribuicao_grupo_dia where dia = %s order by itens desc", (hoje_,))
    else:
        encerram = motivos = marcas_n = []
    for x in pessoas:
        pd = por_pessoa_dia.get(x["user_id"], {})
        x["semana"] = [{"dia": dd.isoformat(), "n": pd.get(dd, 0), "futuro": dd > hoje_} for dd in semana]
        x["encerram"] = [{"produto": e["produto"], "fabricante": e["fabricante"], "evento": e["numero_evento"], "prazo": e["prazo"].isoformat()}
                         for e in encerram if e["uid"] == x["user_id"]]
        x["motivos"] = [{"motivo": m_["motivo"], "n": m_["n"]} for m_ in motivos if m_["uid"] == x["user_id"]]
        x["marcas_hoje"] = [{"marca": nome_grupo(g["grupo"]), "n": g["itens"]} for g in marcas_n if g["uid"] == x["user_id"]][:8]
        x["ranking"] = pessoas.index(x) + 1
    return {"agora": agora.isoformat(timespec="minutes"), "mes": equipe, "hoje": d, "pessoas": pessoas,
            "alertas": alertas, "metas": metas}


def rotas_painel() -> APIRouter:
    r = APIRouter(prefix="/os")

    @r.get("/painel")
    def painel(dias: int = Query(30, ge=1, le=365), conta: Optional[int] = None, u: UsuarioOS = Depends(exigir("fila.ver"))):
        if conta and conta not in u.contas:
            raise HTTPException(status_code=403, detail="Conta nao liberada para voce.")
        with db.conexao() as conn:
            return {"dias": dias, "conta": conta, "indicadores": calcular_painel(conn, u, dias, conta)}

    @r.get("/painel/tv")
    def tv(conta: Optional[int] = None, u: UsuarioOS = Depends(exigir("fila.ver"))):
        if conta and conta not in u.contas:
            raise HTTPException(status_code=403, detail="Conta nao liberada para voce.")
        with db.conexao() as conn:
            return calcular_tv(conn, u, conta)

    @r.get("/painel/desempenho")
    def desempenho(mes: Optional[str] = Query(None, pattern=r"^\d{4}-\d{2}$"), pessoa: List[str] = Query(default=[]),
                   conta: Optional[int] = None, u: UsuarioOS = Depends(exigir("fila.ver"))):
        if conta and conta not in u.contas:
            raise HTTPException(status_code=403, detail="Conta nao liberada para voce.")
        m = date(int(mes[:4]), int(mes[5:]), 1) if mes else date.today().replace(day=1)
        with db.conexao() as conn:
            meses = [x["m"] for x in lista(conn, """select m from (
                                                     select distinct to_char(prazo, 'YYYY-MM') m from itens
                                                     where prazo is not null and contas && %s::bigint[]
                                                     union select distinct to_char(mes, 'YYYY-MM') from desempenho_historico) x
                                                   order by 1 desc limit 24""",
                                           (list(u.contas),))]
            hist = [x for x in pessoa if x and x.startswith("hist:")]
            pessoas = [x for x in pessoa if x and not x.startswith("hist:")]
            if any(not re.fullmatch(r"[0-9a-fA-F-]{36}", x) for x in pessoas) or any(len(x) > 65 for x in hist):
                raise HTTPException(status_code=400, detail="Pessoa invalida.")
            return {**calcular_desempenho(conn, u, m, pessoas, conta, hist), "meses": meses}

    return r
