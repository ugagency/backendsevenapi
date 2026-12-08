-- 014: revisao de possiveis duplicados (codigos Vale diferentes com a mesma descricao completa ou a mesma referencia).
-- Grava o parecer da IA e a decisao da pessoa (juntado | diferentes) por grupo. Idempotente.
do $outer$
declare s text;
begin
  foreach s in array array['os','os_homolog'] loop
    execute format($f$create table if not exists %I.duplicados_revisao (
      chave text primary key, decisao text check (decisao in ('juntado', 'diferentes')), veredito jsonb,
      ia_em timestamptz, decidido_por uuid, decidido_em timestamptz)$f$, s);
    execute format('revoke all on %I.duplicados_revisao from public, anon, authenticated', s);
    execute format('grant select, insert, update, delete on %I.duplicados_revisao to os_app', s);
  end loop;
end $outer$;
