create or replace function role_on(which text) returns integer language sql stable as $$
  with mine as materialized (select g.workspace_id, g.artifact_id, g.role from my_grants() g), its as materialized (select a.workspace_id from artifact a where a.id = which and not a.restricted)
  select max(m.role) from mine m where m.artifact_id = which or m.workspace_id = (select workspace_id from its) $$;
create or replace function role_in(w text) returns integer language sql stable as $$
  with mine as materialized (select g.workspace_id, g.role from my_grants() g) select max(m.role) from mine m where m.workspace_id = w $$;

drop function door.places_with(tsquery, tsquery);
grant create on schema door to office_gate;
set role office_gate;
create function door.places_with(exact tsquery, wide tsquery, files text[]) returns table (artifact_id text, place text, role integer, size integer, fits numeric) language sql stable security definer set search_path = '' as $$
  select e.artifact_id, e.place, e.role, length(e.text), case when e.words operator(pg_catalog.@@) exact then 1 else 0.9 end from public.search_entry e
  where e.organisation_id = (door.context())[1] and e.words operator(pg_catalog.@@) wide and e.artifact_id = any (files) $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.places_with(tsquery, tsquery, text[]) from public;
grant execute on function door.places_with(tsquery, tsquery, text[]) to office_app, office_work;
