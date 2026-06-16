-- SPC do Amor — Supabase schema
-- Cole este arquivo no Supabase > SQL Editor > Run.
-- Login: usuários são criados em Authentication > Users.
-- Permissão: qualquer usuário autenticado pode ver e editar tudo por enquanto.

create table if not exists public.perfis (
  id uuid primary key references auth.users(id) on delete cascade,
  email text,
  nome text,
  papel text not null default 'socio',
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.spc_det (
  id text primary key,
  data jsonb not null,
  updated_at timestamptz not null default now()
);

create table if not exists public.spc_ops (
  id text primary key,
  data jsonb not null,
  updated_at timestamptz not null default now()
);

create table if not exists public.spc_lan (
  id text primary key,
  data jsonb not null,
  updated_at timestamptz not null default now()
);

create or replace function public.set_updated_at()
returns trigger
language plpgsql
as $$
begin
  new.updated_at = now();
  return new;
end;
$$;

drop trigger if exists set_updated_at_perfis on public.perfis;
create trigger set_updated_at_perfis
before update on public.perfis
for each row execute function public.set_updated_at();

drop trigger if exists set_updated_at_spc_det on public.spc_det;
create trigger set_updated_at_spc_det
before update on public.spc_det
for each row execute function public.set_updated_at();

drop trigger if exists set_updated_at_spc_ops on public.spc_ops;
create trigger set_updated_at_spc_ops
before update on public.spc_ops
for each row execute function public.set_updated_at();

drop trigger if exists set_updated_at_spc_lan on public.spc_lan;
create trigger set_updated_at_spc_lan
before update on public.spc_lan
for each row execute function public.set_updated_at();

create or replace function public.criar_perfil_ao_criar_usuario()
returns trigger
language plpgsql
security definer
set search_path = public
as $$
begin
  insert into public.perfis (id, email, nome, papel)
  values (
    new.id,
    new.email,
    coalesce(new.raw_user_meta_data->>'nome', split_part(new.email, '@', 1)),
    'socio'
  )
  on conflict (id) do nothing;
  return new;
end;
$$;

drop trigger if exists on_auth_user_created_spc on auth.users;
create trigger on_auth_user_created_spc
after insert on auth.users
for each row execute function public.criar_perfil_ao_criar_usuario();

alter table public.perfis enable row level security;
alter table public.spc_det enable row level security;
alter table public.spc_ops enable row level security;
alter table public.spc_lan enable row level security;

-- Recria políticas para evitar conflito se você rodar o script mais de uma vez.
drop policy if exists "Equipe autenticada pode ler perfis" on public.perfis;
drop policy if exists "Equipe autenticada pode editar perfis" on public.perfis;
drop policy if exists "Equipe autenticada pode ler detetives" on public.spc_det;
drop policy if exists "Equipe autenticada pode inserir detetives" on public.spc_det;
drop policy if exists "Equipe autenticada pode atualizar detetives" on public.spc_det;
drop policy if exists "Equipe autenticada pode apagar detetives" on public.spc_det;
drop policy if exists "Equipe autenticada pode ler operacoes" on public.spc_ops;
drop policy if exists "Equipe autenticada pode inserir operacoes" on public.spc_ops;
drop policy if exists "Equipe autenticada pode atualizar operacoes" on public.spc_ops;
drop policy if exists "Equipe autenticada pode apagar operacoes" on public.spc_ops;
drop policy if exists "Equipe autenticada pode ler lancamentos" on public.spc_lan;
drop policy if exists "Equipe autenticada pode inserir lancamentos" on public.spc_lan;
drop policy if exists "Equipe autenticada pode atualizar lancamentos" on public.spc_lan;
drop policy if exists "Equipe autenticada pode apagar lancamentos" on public.spc_lan;

create policy "Equipe autenticada pode ler perfis"
on public.perfis for select
to authenticated
using (true);

create policy "Equipe autenticada pode editar perfis"
on public.perfis for all
to authenticated
using (true)
with check (true);

create policy "Equipe autenticada pode ler detetives"
on public.spc_det for select
to authenticated
using (true);

create policy "Equipe autenticada pode inserir detetives"
on public.spc_det for insert
to authenticated
with check (true);

create policy "Equipe autenticada pode atualizar detetives"
on public.spc_det for update
to authenticated
using (true)
with check (true);

create policy "Equipe autenticada pode apagar detetives"
on public.spc_det for delete
to authenticated
using (true);

create policy "Equipe autenticada pode ler operacoes"
on public.spc_ops for select
to authenticated
using (true);

create policy "Equipe autenticada pode inserir operacoes"
on public.spc_ops for insert
to authenticated
with check (true);

create policy "Equipe autenticada pode atualizar operacoes"
on public.spc_ops for update
to authenticated
using (true)
with check (true);

create policy "Equipe autenticada pode apagar operacoes"
on public.spc_ops for delete
to authenticated
using (true);

create policy "Equipe autenticada pode ler lancamentos"
on public.spc_lan for select
to authenticated
using (true);

create policy "Equipe autenticada pode inserir lancamentos"
on public.spc_lan for insert
to authenticated
with check (true);

create policy "Equipe autenticada pode atualizar lancamentos"
on public.spc_lan for update
to authenticated
using (true)
with check (true);

create policy "Equipe autenticada pode apagar lancamentos"
on public.spc_lan for delete
to authenticated
using (true);

-- Habilita realtime nas três tabelas do app.
-- Se alguma linha der erro de "already member", ignore: significa que a tabela já estava no realtime.
alter publication supabase_realtime add table public.spc_det;
alter publication supabase_realtime add table public.spc_ops;
alter publication supabase_realtime add table public.spc_lan;

-- Fase 2 (Bia/equipamentos): quando for restringir acesso, o ideal é separar equipamentos
-- em tabela própria e criar políticas por papel em public.perfis.
