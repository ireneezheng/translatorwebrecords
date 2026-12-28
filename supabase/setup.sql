begin;
create table public.worklogs(
 owner uuid primary key references auth.users(id) on delete cascade,
 username text unique not null check(username ~ '^[a-z][a-z0-9_.-]{2,23}$'),
 payload jsonb not null default '{"rows":[],"approvals":{}}'::jsonb,
 revision bigint not null default 0,
 check(jsonb_typeof(payload->'rows')='array' and jsonb_typeof(payload->'approvals')='object')
);
alter table public.worklogs enable row level security;
revoke all on public.worklogs from public,anon,authenticated;
grant select,update(payload,revision) on public.worklogs to authenticated;
grant select on public.worklogs to service_role;
create policy read_own on public.worklogs for select to authenticated using (owner=(select auth.uid()));
create policy write_own on public.worklogs for update to authenticated using (owner=(select auth.uid())) with check(owner=(select auth.uid()));
commit;
-- After creating the user in Authentication, run separately with actual values
-- insert into public.worklogs(owner,username) values ('USER_UUID','chosen_username');
