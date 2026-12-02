-- 008: busca de provavel fornecedor na internet (sugestoes com a fonte) e sugestao da IA na conferencia.
-- So objetos novos, em os e os_homolog. Aplicar no SQL Editor do Supabase. Idempotente.
do $outer$
declare s text; ddl text := $ddl$
create table if not exists sugestoes_web (
  id bigint generated always as identity primary key,
  produto_id bigint not null references produtos(id) on delete cascade,
  nome text not null, site text, cidade text, uf text, telefone text, email text,
  fonte_url text, motivo text,
  fornecedor_id bigint references fornecedores(id),
  situacao text not null default 'aberta' check (situacao in ('aberta','confirmada','descartada')),
  buscada_por uuid, buscada_em timestamptz not null default now(),
  decidida_por uuid, decidida_em timestamptz);
create index if not exists sugestoes_web_produto_idx on sugestoes_web (produto_id, situacao);
create table if not exists sugestoes_ia_produto (
  id bigint generated always as identity primary key,
  produto_id bigint not null references produtos(id) on delete cascade,
  candidato_id bigint references produtos(id) on delete set null,
  confianca text, motivo text, candidatos int,
  pedida_por uuid, pedida_em timestamptz not null default now());
create index if not exists sugestoes_ia_produto_idx on sugestoes_ia_produto (produto_id, pedida_em desc);
$ddl$;
begin
  foreach s in array array['os','os_homolog'] loop
    execute format('set local search_path = %I', s);
    execute ddl;
    execute format('revoke all on %I.sugestoes_web, %I.sugestoes_ia_produto from public, anon, authenticated', s, s);
    execute format('grant select, insert, update on %I.sugestoes_web, %I.sugestoes_ia_produto to os_app', s, s);
    execute format('grant usage on all sequences in schema %I to os_app', s);
  end loop;
end $outer$;
