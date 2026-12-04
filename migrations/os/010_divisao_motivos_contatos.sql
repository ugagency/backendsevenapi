-- 010: divisao dos itens entre cotadores (usa itens.responsavel_id), motivo de declinio por lista,
-- e varios vendedores por fornecedor. So acrescenta; nada existente muda de sentido. Idempotente.
do $outer$
declare s text; ddl text := $ddl$
alter table declinados add column if not exists categoria text;
create index if not exists itens_responsavel_idx on itens (responsavel_id) where responsavel_id is not null;
alter table itens add column if not exists distribuido_em timestamptz;
alter table itens add column if not exists distribuido_por uuid;

create table if not exists fornecedor_contatos (
  id bigint generated always as identity primary key,
  fornecedor_id bigint not null references fornecedores(id) on delete cascade,
  nome text, email text, telefone text, cargo text,
  principal boolean not null default false,
  ativo boolean not null default true,
  criado_em timestamptz not null default now());
create index if not exists fornecedor_contatos_forn_idx on fornecedor_contatos (fornecedor_id);
create unique index if not exists fornecedor_contatos_principal_uidx on fornecedor_contatos (fornecedor_id) where principal and ativo;

-- o contato que ja existia no cadastro do fornecedor vira o contato principal
insert into fornecedor_contatos (fornecedor_id, nome, email, telefone, principal)
select f.id, nullif(trim(f.contato), ''), nullif(trim(f.email), ''), nullif(trim(f.telefone), ''), true
from fornecedores f
where (nullif(trim(f.contato), '') is not null or nullif(trim(f.email), '') is not null or nullif(trim(f.telefone), '') is not null)
  and not exists (select 1 from fornecedor_contatos c where c.fornecedor_id = f.id);

alter table solicitacoes_cotacao add column if not exists contato_id bigint references fornecedor_contatos(id);

-- lista provisoria de motivos de declinio, ate a Seven mandar a da planilha (editavel em Admin)
insert into parametros (chave, valor) values ('listas.motivos_declinio',
  '["Sem fornecedor para o item", "Preço não competitivo", "Prazo de entrega incompatível", "Fora do nosso segmento", "Quantidade inviável", "Especificação insuficiente", "Prazo do evento curto demais", "Outro"]'::jsonb)
on conflict (chave) do nothing;
$ddl$;
begin
  foreach s in array array['os','os_homolog'] loop
    execute format('set local search_path = %I', s);
    execute ddl;
    execute format('revoke all on %I.fornecedor_contatos from public, anon, authenticated', s);
    execute format('grant select, insert, update on %I.fornecedor_contatos to os_app', s);
    execute format('grant usage on all sequences in schema %I to os_app', s);
  end loop;
end $outer$;
