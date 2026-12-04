-- 011: divisao automatica por marca e por dia.
--   * "Equipe do dia": quem distribui marca as pessoas que cotam hoje. Daí em diante, cada item novo que o robo
--     captura e ainda nao tem responsavel e distribuido sozinho (pg_cron a cada 2 min chama POST /os/tarefas/distribuir).
--   * Regra: no mesmo dia, todos os itens da mesma marca vao para a mesma pessoa. No dia seguinte a marca pode mudar de
--     mao (o sistema evita repetir quem ficou com ela ontem), para ser justo. Item sem marca fica junto com o seu evento.
-- So acrescenta. Idempotente. Aplicar no SQL Editor do Supabase.
do $outer$
declare s text; ddl text := $ddl$
create table if not exists distribuicao_equipe_dia (
  dia date not null, user_id uuid not null, definido_por uuid, definido_em timestamptz not null default now(),
  primary key (dia, user_id));
create table if not exists distribuicao_grupo_dia (
  dia date not null, grupo text not null, user_id uuid not null, itens int not null default 0,
  primary key (dia, grupo));
create index if not exists distribuicao_grupo_dia_user_idx on distribuicao_grupo_dia (dia, user_id);
$ddl$;
begin
  foreach s in array array['os','os_homolog'] loop
    execute format('set local search_path = %I', s);
    execute ddl;
    execute format('revoke all on %I.distribuicao_equipe_dia, %I.distribuicao_grupo_dia from public, anon, authenticated', s, s);
    execute format('grant select, insert, update, delete on %I.distribuicao_equipe_dia, %I.distribuicao_grupo_dia to os_app', s, s);

    execute format($f$
      create or replace function %1$I.distribuicao_tick() returns bigint
      language plpgsql security definer set search_path = %1$I, extensions, pg_temp as $fn$
      declare v_url text; v_token text; v_dia date := (now() at time zone 'America/Sao_Paulo')::date;
      begin
        -- so chama a API se ha equipe do dia e item a cotar sem responsavel
        if not exists (select 1 from distribuicao_equipe_dia where dia = v_dia)
           or not exists (select 1 from itens where andamento = 'a_cotar' and responsavel_id is null
                          and (prazo is null or prazo >= v_dia)) then
          return null;
        end if;
        select valor into v_url from config_interna where chave = 'tarefas.url';
        select valor into v_token from config_interna where chave = 'tarefas.token';
        return net.http_post(
          url := rtrim(v_url, '/') || '/os/tarefas/distribuir',
          body := '{}'::jsonb,
          headers := jsonb_build_object('Content-Type', 'application/json', 'X-Tarefa-Token', v_token),
          timeout_milliseconds := 30000);
      end $fn$$f$, s);
    execute format('revoke all on function %I.distribuicao_tick() from public, anon, authenticated, os_app', s);
  end loop;
end $outer$;

-- Job a cada 2 minutos, so para o schema em uso hoje (os_homolog).
select cron.unschedule('seven-os-distribuir') where exists (select 1 from cron.job where jobname = 'seven-os-distribuir');
select cron.schedule('seven-os-distribuir', '*/2 * * * *', 'select os_homolog.distribuicao_tick();');
