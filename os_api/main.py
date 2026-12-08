import inspect
import logging
import time
from contextlib import asynccontextmanager

import psycopg
from fastapi import APIRouter, Depends, FastAPI
from fastapi.responses import JSONResponse
from fastapi.middleware.cors import CORSMiddleware

from . import VERSAO, db
from .acesso import UsuarioOS, limpar_cache_os, usuario_os
from .admin import rotas_admin
from .assistente import rotas_assistente, rotas_ferramenta_agente
from .buscas import rotas_buscas
from .captura import rotas_captura
from .cotacao import rotas_cotacao
from .distribuicao import rotas_distribuicao, rotas_tarefas_distribuicao
from .duplicados import rotas_duplicados
from .eventos import rotas_eventos
from .fila import rotas_fila
from .fornecedores import rotas_fornecedores
from .identificacao_ia import rotas_ia_admin, rotas_tarefas_ia
from .painel import rotas_painel
from .produtos import rotas_produtos
from .relatorios import rotas_relatorios
from .auth import usuario_atual
from .config import Config

log = logging.getLogger("seven_os")


LENTO_MS = 500


def criar_app(cfg: Config = None, iniciar_banco: bool = True) -> FastAPI:
    cfg = cfg or Config.do_ambiente()

    @asynccontextmanager
    async def ciclo(app):
        if iniciar_banco and cfg.database_url:
            db.iniciar(cfg)
        yield
        db.encerrar()

    # A Vercel liga o OpenTelemetry dela no runtime, numa versao incompativel com a telemetria nativa das FastAPI
    # recentes (TypeError em get_logger em toda chamada). O OS nao usa essa telemetria: desligada.
    extra = {}
    if "telemetry" in inspect.signature(FastAPI.__init__).parameters:
        extra["telemetry"] = {"tracing": False, "metrics": False, "logs": False}
    app = FastAPI(title="Seven OS API", version=VERSAO, lifespan=ciclo, **extra)
    if iniciar_banco:
        db.configurar(cfg)
    app.state.cfg = cfg
    app.add_middleware(
        CORSMiddleware,
        allow_origins=list(cfg.cors_origens),  # lista vazia = nenhuma origem de navegador
        allow_origin_regex=cfg.cors_regex or None,
        allow_methods=["GET", "POST", "PATCH", "PUT", "DELETE"],
        expose_headers=["Content-Disposition"],
        allow_headers=["Authorization", "Content-Type"],
    )

    # Erro de banco vira resposta JSON com CORS (sem isso o navegador so ve "nao foi possivel falar com o servidor").
    # Tabela ou coluna inexistente quase sempre e migracao pendente no Supabase: a mensagem diz isso.
    @app.exception_handler(psycopg.errors.UndefinedTable)
    @app.exception_handler(psycopg.errors.UndefinedColumn)
    @app.exception_handler(psycopg.errors.UndefinedFunction)
    async def migracao_pendente(request, exc):
        log.error("migracao pendente? %s %s: %s", request.method, request.url.path, exc)
        return JSONResponse(status_code=503, content={"detail": "O banco ainda nao tem a atualizacao desta funcao. "
                                                                "Rode no Supabase as migracoes pendentes (migrations/os) e tente de novo."})

    @app.exception_handler(psycopg.Error)
    async def erro_banco(request, exc):
        log.exception("erro de banco em %s %s", request.method, request.url.path)
        return JSONResponse(status_code=500, content={"detail": "Erro no banco de dados. Tente de novo; se continuar, avise o suporte."})

    @app.middleware("http")
    async def tempo(request, call_next):
        """Mede cada chamada (cabecalho Server-Timing, visivel no F12 do navegador) e avisa no console
        as lentas. Alteracao na administracao limpa o cache de cadastro."""
        t0 = time.perf_counter()
        resposta = await call_next(request)
        ms = (time.perf_counter() - t0) * 1000
        resposta.headers["Server-Timing"] = f"os;dur={ms:.0f}"
        if request.method != "GET" and request.url.path.startswith("/os/admin"):
            limpar_cache_os()
        if ms > LENTO_MS:
            print(f"[os_api] lento {ms:.0f} ms {request.method} {request.url.path}", flush=True)
        return resposta

    # Unica rota sem login.
    publico = APIRouter(prefix="/os")

    @publico.get("/saude")
    def saude():
        return {"versao": VERSAO, "schema": cfg.schema, "banco": db.testar()}

    # Tudo o mais exige login valido (token do Supabase Auth). Perfis e permissoes entram na Spec 01.
    protegido = APIRouter(prefix="/os", dependencies=[Depends(usuario_atual)])

    @protegido.get("/eu")
    def eu(u: UsuarioOS = Depends(usuario_os)):
        return {"id": u.id, "email": u.email, "nome": u.nome, "perfil": u.perfil,
                "permissoes": sorted(u.permissoes), "contas": list(u.contas_detalhe)}

    app.include_router(publico)
    app.include_router(rotas_ferramenta_agente())  # protegida pelo codigo de sessao do agente, nao pelo login
    app.include_router(rotas_tarefas_ia())  # chamada pelo pg_cron, protegida pelo token OS_TAREFAS_TOKEN
    app.include_router(rotas_tarefas_distribuicao())  # pg_cron: itens novos entre a equipe do dia
    app.include_router(protegido)
    for rotas in (rotas_admin, rotas_fila, rotas_produtos, rotas_fornecedores, rotas_cotacao, rotas_captura,
                  rotas_painel, rotas_assistente, rotas_relatorios, rotas_eventos, rotas_buscas, rotas_ia_admin, rotas_distribuicao, rotas_duplicados):
        app.include_router(rotas(), dependencies=[Depends(usuario_atual)])
    return app


def app_factory() -> FastAPI:
    return criar_app()
