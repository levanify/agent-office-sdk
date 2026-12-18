create table licence_time (
  one boolean primary key default true check (one), issued timestamptz not null, latest timestamptz not null,
  ahead_last timestamptz, ahead_seconds double precision, check ((ahead_last is null) = (ahead_seconds is null)));
alter table licence_time enable row level security;
create policy door on licence_time to office_gate using (true) with check (true);
grant select, insert, update on licence_time to office_gate;

grant create on schema door to office_gate;
set role office_gate;
create function door.licence_time(licence_issued timestamptz) returns table (issued timestamptz, latest timestamptz, ahead_last timestamptz, ahead_seconds double precision) language plpgsql security definer set search_path = '' as $$ begin
  insert into public.licence_time (issued, latest) values (licence_issued, licence_issued) on conflict do nothing;
  return query select t.issued, t.latest, t.ahead_last, t.ahead_seconds from public.licence_time t for update; end $$;
create function door.keep_licence_time(its_issued timestamptz, its_latest timestamptz, its_ahead_last timestamptz, its_ahead_seconds double precision) returns void language sql security definer set search_path = '' as $$
  update public.licence_time set issued = its_issued, latest = its_latest, ahead_last = its_ahead_last, ahead_seconds = its_ahead_seconds $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.licence_time(timestamptz), door.keep_licence_time(timestamptz, timestamptz, timestamptz, double precision) from public;
grant execute on function door.licence_time(timestamptz), door.keep_licence_time(timestamptz, timestamptz, timestamptz, double precision) to office_door;
