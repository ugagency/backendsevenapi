-- Sinaliza se o evento exige anexo de resposta a proposta tecnica e/ou comercial
-- (asterisco no Coupa). Valores: Tecnica | Comercial | Tecnica e Comercial | Nenhuma | Nao verificado.
-- Vazio = evento capturado antes desta coluna existir.
alter table public.eventos_coletados add column if not exists proposta_obrigatoria text;
