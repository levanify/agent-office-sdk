create table app_version (
  organisation_id text not null default here() references organisation (id) on delete cascade, app text not null, version text not null, since timestamptz not null default now(), primary key (organisation_id, app));
create table action_use (
  organisation_id text not null default here() references organisation (id) on delete cascade, app text not null, action text not null, door text not null check (door in ('http', 'mcp')), version text not null, last_on date not null default current_date,
  primary key (organisation_id, app, action, door, version));
do $$ declare t text; begin
  foreach t in array array['app_version', 'action_use'] loop
    execute format('alter table %I enable row level security', t);
    execute format('create policy own on %I to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()))', t);
    execute format('grant select, insert, update on %I to office_rows', t);
    execute format('create policy door on %I for select to office_gate using (true)', t);
    execute format('grant select on %I to office_gate', t);
  end loop;
end $$;
grant create on schema door to office_gate;
set role office_gate;
create function door.who_uses(days integer) returns table (organisation text, app text, action text, door text, version text, last_on text) language sql stable security definer set search_path = '' as $$
  select u.organisation_id, u.app, u.action, u.door, u.version, to_char(u.last_on, 'YYYY-MM-DD') from public.action_use u where u.last_on >= current_date - days order by u.last_on desc, u.organisation_id, u.app, u.action $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.who_uses(integer) from public;
grant execute on function door.who_uses(integer) to office_work;
