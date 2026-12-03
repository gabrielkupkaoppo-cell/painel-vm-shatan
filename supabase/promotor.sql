-- Painel VM Shatan: promotor da loja (pergunta "Essa Loja Possui Promotor?")
-- Pode rodar mais de uma vez sem problema.
alter table public.envios add column if not exists promotor_tipo text;

drop function if exists public.promotores_lojas();
create function public.promotores_lojas()
returns table (canal text, loja_raw text, data timestamptz, nome text, cargo text, promotor_tipo text)
language sql stable security definer set search_path = public
as $$
  select e.canal::text, e.loja_raw::text, e.data, e.nome::text, e.cargo::text, e.promotor_tipo
  from public.envios e
$$;

revoke all on function public.promotores_lojas() from public, anon;
grant execute on function public.promotores_lojas() to authenticated;
