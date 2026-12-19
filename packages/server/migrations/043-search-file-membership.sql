grant create on schema door to office_gate;
set role office_gate;
create or replace function door.places_with(exact tsquery, wide tsquery, files text[])
returns table (artifact_id text, place text, role integer, size integer, fits numeric)
language sql stable security definer set search_path = '' as $$
  with matched as materialized (
    select e.artifact_id, e.place, e.role, length(e.text) as size,
      case when e.words operator(pg_catalog.@@) exact then 1 else 0.9 end as fits
    from public.search_entry e
    where e.organisation_id = (door.context())[1] and e.words operator(pg_catalog.@@) wide
  )
  select m.artifact_id, m.place, m.role, m.size, m.fits
  from matched m where m.artifact_id in (select pg_catalog.unnest(files))
$$;
reset role;
revoke create on schema door from office_gate;
