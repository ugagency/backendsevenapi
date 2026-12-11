-- 015: historico do desempenho (setembro e outubro de 2026), copiado do Power BI "Desempenho VALE" da Seven em 11/12/2026.
-- O Desempenho do Seven OS usa estes numeros nos meses em que a equipe ainda nao trabalhava no sistema.
-- So acrescenta. Idempotente. Conferido: set = 10.906 linhas e 1.774 apresentadas; out = 8.684 e 1.616.
do $outer$
declare s text; ddl text := $ddl$
create table if not exists desempenho_historico (
  mes date not null, pessoa text not null, status text not null, linhas int not null,
  fonte text not null default 'Power BI da Seven', primary key (mes, pessoa, status));
create table if not exists desempenho_historico_orcado (
  mes date not null, pessoa text not null, orcado numeric(16,2) not null,
  fonte text not null default 'Power BI da Seven', primary key (mes, pessoa));
insert into desempenho_historico (mes, pessoa, status, linhas) values
  ('2026-09-01', 'DUDA', 'Fornecedor não respondeu', 2365),
  ('2026-09-01', 'DUDA', 'Preço apresentado ao cliente', 835),
  ('2026-09-01', 'DUDA', 'Declinei por análise própria', 381),
  ('2026-09-01', 'DUDA', 'Falta informações ou divergências', 302),
  ('2026-09-01', 'DUDA', 'Fornecedor já atende o cliente final', 113),
  ('2026-09-01', 'DUDA', 'Fornecedor não respondeu a tempo', 106),
  ('2026-09-01', 'DUDA', 'Não trabalham com revenda', 17),
  ('2026-09-01', 'FLAVIANE', 'Fornecedor não respondeu', 836),
  ('2026-09-01', 'FLAVIANE', 'Preço apresentado ao cliente', 341),
  ('2026-09-01', 'FLAVIANE', 'Não enviei ainda ao fornecedor', 209),
  ('2026-09-01', 'FLAVIANE', 'Fornecedor já atende o cliente final', 56),
  ('2026-09-01', 'FLAVIANE', 'Falta informações ou divergências', 29),
  ('2026-09-01', 'FLAVIANE', 'Fornecedor não respondeu a tempo', 24),
  ('2026-09-01', 'JOÃO VITOR', 'Declinei por análise própria', 1166),
  ('2026-09-01', 'JOÃO VITOR', 'Não enviei ainda ao fornecedor', 856),
  ('2026-09-01', 'JOÃO VITOR', 'Fornecedor não respondeu', 833),
  ('2026-09-01', 'JOÃO VITOR', 'Falta informações ou divergências', 738),
  ('2026-09-01', 'JOÃO VITOR', 'Fornecedor já atende o cliente final', 602),
  ('2026-09-01', 'JOÃO VITOR', 'Preço apresentado ao cliente', 598),
  ('2026-09-01', 'JOÃO VITOR', 'Fornecedor não respondeu a tempo', 362),
  ('2026-09-01', 'JOÃO VITOR', 'Indisponibilidade do item', 113),
  ('2026-09-01', 'JOÃO VITOR', 'Não trabalham com revenda', 20),
  ('2026-09-01', 'JOÃO VITOR', 'Não atinge faturamento mínimo ou quantidade mínima', 4),
  ('2026-10-01', 'DUDA', 'Fornecedor não respondeu', 1552),
  ('2026-10-01', 'DUDA', 'Preço apresentado ao cliente', 642),
  ('2026-10-01', 'DUDA', 'Fornecedor não respondeu a tempo', 268),
  ('2026-10-01', 'DUDA', 'Declinei por análise própria', 186),
  ('2026-10-01', 'DUDA', 'Não trabalham com revenda', 134),
  ('2026-10-01', 'DUDA', 'Falta informações ou divergências', 104),
  ('2026-10-01', 'DUDA', 'Fornecedor já atende o cliente final', 51),
  ('2026-10-01', 'DUDA', 'Não atinge faturamento mínimo ou quantidade mínima', 3),
  ('2026-10-01', 'FLAVIANE', 'Fornecedor não respondeu', 2239),
  ('2026-10-01', 'FLAVIANE', 'Preço apresentado ao cliente', 409),
  ('2026-10-01', 'FLAVIANE', 'Fornecedor já atende o cliente final', 61),
  ('2026-10-01', 'FLAVIANE', 'Não atinge faturamento mínimo ou quantidade mínima', 48),
  ('2026-10-01', 'FLAVIANE', 'Falta informações ou divergências', 41),
  ('2026-10-01', 'FLAVIANE', 'Fornecedor não respondeu a tempo', 14),
  ('2026-10-01', 'FLAVIANE', 'Declinei por análise própria', 4),
  ('2026-10-01', 'JOÃO VITOR', 'Fornecedor não respondeu', 718),
  ('2026-10-01', 'JOÃO VITOR', 'Preço apresentado ao cliente', 565),
  ('2026-10-01', 'JOÃO VITOR', 'Declinei por análise própria', 462),
  ('2026-10-01', 'JOÃO VITOR', 'Fornecedor já atende o cliente final', 428),
  ('2026-10-01', 'JOÃO VITOR', 'Fornecedor não respondeu a tempo', 320),
  ('2026-10-01', 'JOÃO VITOR', 'Falta informações ou divergências', 174),
  ('2026-10-01', 'JOÃO VITOR', 'Não enviei ainda ao fornecedor', 109),
  ('2026-10-01', 'JOÃO VITOR', 'Indisponibilidade do item', 102),
  ('2026-10-01', 'JOÃO VITOR', 'Não atinge faturamento mínimo ou quantidade mínima', 25),
  ('2026-10-01', 'JOÃO VITOR', 'Não trabalham com revenda', 25)
on conflict (mes, pessoa, status) do update set linhas = excluded.linhas;
insert into desempenho_historico_orcado (mes, pessoa, orcado) values
  ('2026-09-01', 'DUDA', 19270608.33),
  ('2026-09-01', 'FLAVIANE', 2868073.47),
  ('2026-09-01', 'JOÃO VITOR', 18317190.00),
  ('2026-10-01', 'DUDA', 18087357.78),
  ('2026-10-01', 'FLAVIANE', 7693858.00),
  ('2026-10-01', 'JOÃO VITOR', 25231755.52)
on conflict (mes, pessoa) do update set orcado = excluded.orcado;
$ddl$;
begin
  foreach s in array array['os','os_homolog'] loop
    if exists (select 1 from pg_namespace where nspname = s) then
      execute format('set local search_path = %I', s);
      execute ddl;
      execute format('revoke all on %I.desempenho_historico, %I.desempenho_historico_orcado from public, anon, authenticated', s, s);
      execute format('grant select, insert, update, delete on %I.desempenho_historico, %I.desempenho_historico_orcado to os_app', s, s);
    end if;
  end loop;
end $outer$;
