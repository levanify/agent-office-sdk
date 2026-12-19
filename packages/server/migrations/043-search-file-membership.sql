grant create on schema door to office_gate;
set role office_gate;
create or replace function door.places_with(exact tsquery, wide tsquery, files text[])
returns table (artifact_id text, place text, role integer, size integer, fits numeric)
language plpgsql stable security definer set search_path = '' set enable_indexscan = off as $$
declare
  allowed jsonb;
begin
  select jsonb_object_agg(id, true) into allowed from unnest(files) as f(id) where id is not null;
  return query
    select e.artifact_id, e.place, e.role, length(e.text), case when e.words operator(pg_catalog.@@) exact then 1 else 0.9 end
    from public.search_entry e
    where e.organisation_id = (door.context())[1] and e.words operator(pg_catalog.@@) wide and allowed operator(pg_catalog.?) e.artifact_id;
end
$$;
reset role;
revoke create on schema door from office_gate;
