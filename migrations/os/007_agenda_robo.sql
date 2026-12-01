-- 007: disparo automatico do robo nos horarios da agenda (parametro robo.agenda).
--
-- Como funciona
--   * Um job do pg_cron roda a cada minuto e chama <schema>.agenda_tick().
--   * agenda_tick() olha os horarios salvos em Admin > Robo (horario de Brasilia). Quando chega
--     um horario que ainda nao foi disparado hoje (tolerancia de 10 minutos, para o caso de o
--     cron atrasar), registra o disparo e chama o robo da VPS pelo pg_net:
--         POST <robo.url>/run-robot?data=DDMMAAAA&conta=todas
--     A data e a de hoje; o robo pula os eventos ja gravados, entao cada rodada traz so o novo.
--   * agenda_conferir() le a resposta do robo e marca a execucao como sucesso (disparo aceito)
--     ou falha (robo ocupado, fora do ar, conta sem senha), com o motivo.
--   * O que o robo grava continua chegando na fila pelo job seven-os-sincronizar (a cada 2 min).
--
-- Aplicar no SQL Editor do Supabase. Idempotente. Cria para os_homolog (o schema em uso hoje)
-- e para os (para o dia em que o OS passar a usar o schema definitivo).

create extension if not exists pg_net with schema extensions;

do $do$
declare s text;
begin
  foreach s in array array['os_homolog', 'os'] loop
    -- tabela de controle: um disparo por dia e horario
    execute format($f$
      create table if not exists %1$I.agenda_disparos (
        dia date not null,
        horario text not null,
        disparado_em timestamptz not null default now(),
        execucao_id bigint references %1$I.execucoes(id),
        http_id bigint,
        url text,
        primary key (dia, horario)
      )$f$, s);
    execute format('revoke all on %I.agenda_disparos from public, anon, authenticated', s);
    execute format('grant select on %I.agenda_disparos to os_app', s);

    -- endereco do robo: fica fora da tela de parametros (a API recusa chave desconhecida no PUT)
    execute format($f$
      insert into %1$I.parametros (chave, valor) values ('robo.url', to_jsonb('https://srv1002700.hstgr.cloud'::text))
      on conflict (chave) do nothing$f$, s);

    -- dispara uma rodada agora. p_simular = true pede ao robo o modo simulacao (nao grava nada).
    execute format($f$
      create or replace function %1$I.agenda_disparar(p_horario text, p_simular boolean default false)
      returns bigint language plpgsql security definer set search_path = %1$I, extensions, pg_temp as $fn$
      declare
        v_hoje date := (now() at time zone 'America/Sao_Paulo')::date;
        v_url text;
        v_exec bigint;
        v_http bigint;
        v_params jsonb;
      begin
        select valor #>> '{}' into v_url from parametros where chave = 'robo.url';
        if v_url is null or v_url = '' then
          raise exception 'Parametro robo.url nao configurado.';
        end if;
        -- um disparo por dia e horario; se ja existe, nao faz nada
        insert into agenda_disparos (dia, horario) values (v_hoje, p_horario) on conflict do nothing;
        if not found then
          return null;
        end if;
        insert into execucoes (origem, situacao) values ('agenda', 'rodando') returning id into v_exec;
        v_params := jsonb_build_object('data', to_char(v_hoje, 'DDMMYYYY'), 'conta', 'todas');
        if p_simular then
          v_params := v_params || jsonb_build_object('simular', 'true');
        end if;
        v_http := net.http_post(
          url := rtrim(v_url, '/') || '/run-robot',
          body := '{}'::jsonb,
          params := v_params,
          timeout_milliseconds := 30000);
        update agenda_disparos set execucao_id = v_exec, http_id = v_http,
               url = rtrim(v_url, '/') || '/run-robot?' || (select string_agg(k || '=' || v, '&') from jsonb_each_text(v_params) as t(k, v))
         where dia = v_hoje and horario = p_horario;
        return v_exec;
      end $fn$$f$, s);

    -- chamado a cada minuto: dispara os horarios da agenda que chegaram (ate 10 min de atraso)
    execute format($f$
      create or replace function %1$I.agenda_tick()
      returns void language plpgsql security definer set search_path = %1$I, extensions, pg_temp as $fn$
      declare
        v_agora timestamp := now() at time zone 'America/Sao_Paulo';
        v_h text;
      begin
        for v_h in
          select h from parametros p, jsonb_array_elements_text(p.valor -> 'horarios') h
           where p.chave = 'robo.agenda'
             and (v_agora::date + h::time) <= v_agora
             and (v_agora::date + h::time) > v_agora - interval '10 minutes'
           order by h
        loop
          perform agenda_disparar(v_h, false);
        end loop;
      end $fn$$f$, s);

    -- le a resposta do robo e fecha a execucao
    execute format($f$
      create or replace function %1$I.agenda_conferir()
      returns void language plpgsql security definer set search_path = %1$I, extensions, pg_temp as $fn$
      begin
        update execucoes e set
          terminada_em = now(),
          situacao = case when r.status_code between 200 and 299 then 'sucesso' else 'falha' end,
          erro = case
                   when r.status_code between 200 and 299 then null
                   when r.status_code = 409 then 'Robo ocupado (outra captura em andamento). ' || left(coalesce(r.content, ''), 300)
                   when r.timed_out then 'O robo nao respondeu a tempo.'
                   when r.status_code is null then 'Falha ao chamar o robo: ' || coalesce(r.error_msg, 'sem detalhe')
                   else 'Robo respondeu ' || r.status_code || ': ' || left(coalesce(r.content, ''), 300)
                 end
        from agenda_disparos d join net._http_response r on r.id = d.http_id
        where e.id = d.execucao_id and e.origem = 'agenda' and e.situacao = 'rodando';

        -- sem resposta depois de 15 min (resposta expirou ou o pg_net falhou): marca falha
        update execucoes e set terminada_em = now(), situacao = 'falha', erro = 'Sem resposta do robo.'
        where e.origem = 'agenda' and e.situacao = 'rodando' and e.iniciada_em < now() - interval '15 minutes';
      end $fn$$f$, s);

    execute format('revoke all on function %1$I.agenda_disparar(text, boolean), %1$I.agenda_tick(), %1$I.agenda_conferir() from public, anon, authenticated', s);
  end loop;
end $do$;

-- Job a cada minuto, so para o schema em uso hoje (os_homolog).
-- No dia em que o OS passar para o schema os: desagendar este e agendar o mesmo com os.
select cron.unschedule('seven-os-agenda') where exists (select 1 from cron.job where jobname = 'seven-os-agenda');
select cron.schedule('seven-os-agenda', '* * * * *', 'select os_homolog.agenda_tick(); select os_homolog.agenda_conferir();');
