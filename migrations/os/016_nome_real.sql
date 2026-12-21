-- 016: nome real de cada acesso, visto so pelo administrador. Na tela e na TV a equipe aparece pelo nome do acesso
-- (Portal1, Portal2, Portal3); o administrador ve quem e cada um. Idempotente.
do $outer$
declare s text;
begin
  foreach s in array array['os','os_homolog'] loop
    execute format('alter table %I.usuarios add column if not exists nome_real text', s);
  end loop;
end $outer$;
