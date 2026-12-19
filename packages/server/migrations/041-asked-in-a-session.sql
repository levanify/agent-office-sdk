alter table arrival add column asked_in text;

grant create on schema door to office_gate;
set role office_gate;
create or replace function door.arrived(arrival_key text) returns table (person text, email text, organisation text, app text, app_name text, kind text, only_reads boolean, print text) language sql stable security definer set search_path = '' as $$
  select p.name, a.email, o.name, a.app, a.app_name, a.kind, a.only_reads, door.print(jsonb_build_array(a.id, a.person_id, a.organisation_id, a.app, a.app_name, a.kind, a.only_reads, a.resource)::text)
  from public.arrival a join public.person p on p.id = a.person_id left join public.organisation o on o.id = a.organisation_id
  where a.key_print = door.print(arrival_key) and a.used_at is null and a.ends_at > now() and (a.asked_in is null or door.holds(a.organisation_id, a.asked_in) is not null) $$;
create or replace function door.begin_session(which text, for_client text) returns table (session_id text, key text, refresh text, key_ends_at timestamptz) language plpgsql security definer set search_path = '' as $$
declare a record; new_key text; new_refresh text; its_end timestamptz; its_id text := door.fresh_id('s_'); begin
  update public.arrival x set used_at = now() where x.id = which and x.used_at is null and x.organisation_id is not null
    and exists (select from public.member m where m.organisation_id = x.organisation_id and m.person_id = x.person_id and m.left_at is null) returning * into a;
  if not found or (a.asked_in is not null and door.holds(a.organisation_id, a.asked_in) is null) then raise exception 'no_session'; end if;
  if a.signed_with is not null then perform from public.signing_key k where k.organisation_id = a.organisation_id and k.id = a.signed_with and k.ended_at is null for share; if not found then raise exception 'no_session'; end if; end if;
  new_key := door.fresh_key(case a.kind when 'web' then 'ow_' else 'ok_' end); its_end := now() + make_interval(days => a.days, hours => a.hours);
  if for_client is not null then new_refresh := door.fresh_key('or_'); end if;
  insert into public.session (organisation_id, id, person_id, app, app_name, kind, only_reads, resource, client_id, key_print, key_ends_at, refresh_print, ends_at, signed_with)
    values (a.organisation_id, its_id, a.person_id, a.app, a.app_name, a.kind, a.only_reads, a.resource, for_client, door.print(new_key), case when for_client is null then its_end else now() + interval '1 hour' end, door.print(new_refresh), its_end, a.signed_with);
  return query select its_id, new_key, new_refresh, case when for_client is null then its_end else now() + interval '1 hour' end; end $$;
create or replace function door.ask_for(web_key text, for_app text, for_app_name text, for_kind text, reads_only boolean, for_resource text, for_days integer) returns text language plpgsql security definer set search_path = '' as $$
declare s record; key text := door.fresh_key('ar_'); begin
  select x.*, p.email into s from public.session x join public.member m on m.organisation_id = x.organisation_id and m.person_id = x.person_id join public.person p on p.id = x.person_id
    where x.key_print = door.print(web_key) and x.kind = 'web' and x.ended_at is null and x.ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if;
  if for_kind = 'web' then raise exception 'not_allowed'; end if;
  insert into public.arrival (id, key_print, person_id, email, email_checked, app, app_name, kind, only_reads, resource, organisation_id, days, signed_with, asked_in)
    values (door.fresh_id('r_'), door.print(key), s.person_id, s.email, false, for_app, for_app_name, for_kind, reads_only, for_resource, s.organisation_id, least(for_days, 365), s.signed_with, s.id);
  return key; end $$;
reset role;
revoke create on schema door from office_gate;
