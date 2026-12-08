begin;

create table if not exists public.bie_projects (
  id uuid primary key default gen_random_uuid(),
  owner_id uuid not null default auth.uid() references auth.users(id) on delete cascade,
  name text not null check (char_length(btrim(name)) between 1 and 120),
  records jsonb not null default '[]'::jsonb check (jsonb_typeof(records) = 'array'),
  revision bigint not null default 0
);

alter table public.bie_projects enable row level security;
revoke all on public.bie_projects from public, anon, authenticated;
grant select, delete on public.bie_projects to authenticated;
grant insert (name), update (name, records, revision) on public.bie_projects to authenticated;

drop policy if exists bie_own_projects on public.bie_projects;
create policy bie_own_projects on public.bie_projects
  for all to authenticated
  using ((select auth.uid()) = owner_id)
  with check ((select auth.uid()) = owner_id);

commit;
