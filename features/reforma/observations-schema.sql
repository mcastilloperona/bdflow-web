create table public.bdflow_reforma_observations (
 id uuid primary key default gen_random_uuid(),
 operation_id uuid not null unique,
 user_id uuid not null references auth.users(id),
 notes text not null default '' check(length(notes)<=10000),
 foreign key (user_id,operation_id) references public.bdflow_reforma_operations(user_id,id)
);
alter table public.bdflow_reforma_observations enable row level security;
revoke all on public.bdflow_reforma_observations from public, anon, authenticated;
grant select,insert,update on public.bdflow_reforma_observations to authenticated;
create policy observations_select on public.bdflow_reforma_observations for select to authenticated using (
 user_id=(select auth.uid()) and exists(select 1 from public.bdflow_access a where a.user_id=(select auth.uid())));
create policy observations_insert on public.bdflow_reforma_observations for insert to authenticated with check (
 user_id=(select auth.uid()) and exists(select 1 from public.bdflow_access a where a.user_id=(select auth.uid())));
create policy observations_update on public.bdflow_reforma_observations for update to authenticated using (
 user_id=(select auth.uid()) and exists(select 1 from public.bdflow_access a where a.user_id=(select auth.uid()))) with check (
 user_id=(select auth.uid()) and exists(select 1 from public.bdflow_access a where a.user_id=(select auth.uid())));
create index bdflow_reforma_observations_user on public.bdflow_reforma_observations(user_id);
