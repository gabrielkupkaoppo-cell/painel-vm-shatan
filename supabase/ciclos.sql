-- Painel VM Shatan: ciclos de fotos (ex.: 45 dias) do Resumo
-- Pode rodar mais de uma vez sem problema.
create table if not exists public.ciclos (
  id bigint generated always as identity primary key,
  inicio date not null,
  fim date not null,
  dias int not null default 45,
  status text not null default 'ativo',          -- ativo | fechado
  base jsonb not null default '[]'::jsonb,       -- lojas do ciclo (congeladas no início)
  fora jsonb not null default '[]'::jsonb,       -- lojas que ficaram de fora
  regras jsonb not null default '{}'::jsonb,
  resultado jsonb,                               -- números finais, gravados ao encerrar
  criado_em timestamptz not null default now(),
  criado_por_email text,
  fechado_em timestamptz
);
create unique index if not exists ciclos_um_ativo on public.ciclos (status) where status = 'ativo';

alter table public.ciclos enable row level security;
drop policy if exists ciclos_ler on public.ciclos;
create policy ciclos_ler on public.ciclos for select to anon, authenticated using (true);
drop policy if exists ciclos_admin on public.ciclos;
create policy ciclos_admin on public.ciclos for all to authenticated
  using (exists (select 1 from public.perfis p where p.id = auth.uid() and p.papel = 'admin' and p.ativo))
  with check (exists (select 1 from public.perfis p where p.id = auth.uid() and p.papel = 'admin' and p.ativo));
grant select on public.ciclos to anon, authenticated;
grant insert, update, delete on public.ciclos to authenticated;
