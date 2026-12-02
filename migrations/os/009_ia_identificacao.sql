-- 009: identificacao com apoio de IA (proposta, etapa 1) e processamento automatico, inclusive do passivo.
--
-- Como funciona
--   * Produto que cai em 'conferir' (descricao sem fabricante/referencia e sem estrutura) fica com ia_processado_em vazio.
--   * A cada 3 minutos o pg_cron chama <schema>.ia_tick(). Se houver produto pendente, ele chama a API do Seven OS
--     (POST /os/tarefas/ia, com o token desta base). A API manda a descricao para a IA, que extrai fabricante,
--     referencia e especificacao. Com referencia ou especificacao completa, o produto vira 'provavel' (metodo 'ia') e sai
--     da conferencia. Sem isso, continua em 'conferir' e ganha uma sugestao pronta de produto parecido.
--   * O passivo (todos os produtos 'conferir' de hoje) e processado do mesmo jeito, alguns por rodada.
--
-- Aplicar no SQL Editor do Supabase. Idempotente. Depois, copiar o token (select no fim) para a variavel
-- OS_TAREFAS_TOKEN do projeto seven-os-api na Vercel e fazer um novo deploy.
do $do$
declare s text;
begin
  foreach s in array array['os_homolog', 'os'] loop
    execute format('alter table %I.produtos add column if not exists ia_extracao jsonb', s);
    execute format('alter table %I.produtos add column if not exists ia_processado_em timestamptz', s);
    execute format('create index if not exists produtos_ia_pendente_idx on %I.produtos (id) where nivel = ''conferir'' and ia_processado_em is null and juntado_em is null', s);
    execute format('alter table %I.sugestoes_ia_produto add column if not exists origem text not null default ''botao''', s);

    -- segredos que so o banco le (o os_app nao enxerga esta tabela)
    execute format('create table if not exists %I.config_interna (chave text primary key, valor text not null)', s);
    execute format('revoke all on %I.config_interna from public, anon, authenticated, os_app', s);
    execute format($f$insert into %1$I.config_interna values ('tarefas.url', 'https://seven-os-api.vercel.app') on conflict do nothing$f$, s);
    execute format($f$insert into %1$I.config_interna values ('tarefas.token', replace(gen_random_uuid()::text || gen_random_uuid()::text, '-', '')) on conflict do nothing$f$, s);

    execute format($f$
      create or replace function %1$I.ia_tick() returns bigint
      language plpgsql security definer set search_path = %1$I, extensions, pg_temp as $fn$
      declare v_url text; v_token text;
      begin
        if not exists (select 1 from produtos where nivel = 'conferir' and ia_processado_em is null and juntado_em is null) then
          return null;
        end if;
        select valor into v_url from config_interna where chave = 'tarefas.url';
        select valor into v_token from config_interna where chave = 'tarefas.token';
        return net.http_post(
          url := rtrim(v_url, '/') || '/os/tarefas/ia',
          body := '{}'::jsonb,
          headers := jsonb_build_object('Content-Type', 'application/json', 'X-Tarefa-Token', v_token),
          timeout_milliseconds := 60000);
      end $fn$$f$, s);
    execute format('revoke all on function %I.ia_tick() from public, anon, authenticated, os_app', s);
  end loop;
end $do$;

-- Job a cada 3 minutos, so para o schema em uso hoje (os_homolog). No corte para 'os', trocar aqui.
select cron.unschedule('seven-os-ia') where exists (select 1 from cron.job where jobname = 'seven-os-ia');
select cron.schedule('seven-os-ia', '*/3 * * * *', 'select os_homolog.ia_tick();');

-- Token para a variavel OS_TAREFAS_TOKEN da Vercel (projeto seven-os-api):
select valor as os_tarefas_token from os_homolog.config_interna where chave = 'tarefas.token';
