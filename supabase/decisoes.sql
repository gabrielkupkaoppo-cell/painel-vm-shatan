-- Painel VM Shatan: datas de envio e de aprovação de cada loja (sem nomes), para o Resumo usar a regra dos 30 dias.
-- Pode rodar mais de uma vez sem problema.
drop function if exists public.decisoes_lojas();
create function public.decisoes_lojas()
returns table (key text, data timestamptz, canal text, loja_raw text, status text, motivos text, obs text, revisado_em timestamptz, canal_corrigido text, loja_corrigida text)
language sql stable security definer set search_path = public
as $$
  select e.key::text, e.data, e.canal::text, e.loja_raw::text,
         r.status::text, r.motivos::text, r.obs::text, r.revisado_em, r.canal_corrigido::text, r.loja_corrigida::text
  from public.envios e
  left join public.revisoes r on r.key = e.key
$$;
revoke all on function public.decisoes_lojas() from public, anon;
grant execute on function public.decisoes_lojas() to authenticated;
