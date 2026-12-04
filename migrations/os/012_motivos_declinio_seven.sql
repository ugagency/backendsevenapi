-- 012: troca a lista provisoria de motivos de declinio pela da planilha da Seven (coluna STATUS, enviada em 04/12/2026).
-- So troca se a lista ainda for a provisoria da 010 (nao desfaz edicao feita no Admin). Idempotente.
-- "Preco apresentado ao cliente" e "Nao enviei ainda ao fornecedor" da planilha nao sao declinio: no OS sao os andamentos
-- "Enviada ao Coupa" e "A cotar / Em cotacao".
do $$
declare s text;
begin
  foreach s in array array['os','os_homolog'] loop
    execute format($f$update %I.parametros set valor = %L::jsonb
      where chave = 'listas.motivos_declinio' and valor ? 'Prazo do evento curto demais'$f$, s, '["Fornecedor não respondeu", "Fornecedor não respondeu a tempo", "Declinei por análise própria", "Falta informações ou divergências", "Fornecedor já atende o cliente final", "Não trabalham com revenda", "Não atinge faturamento mínimo ou quantidade mínima"]');
  end loop;
end $$;
