grant create on schema door to office_gate;
set role office_gate;
create or replace function door.ask_for(web_key text, for_app text, for_app_name text, for_kind text, reads_only boolean, for_resource text, for_days integer) returns text language plpgsql security definer set search_path = '' as $$
declare s record; key text := door.fresh_key('ar_'); begin
  select x.*, p.email into s from public.session x join public.member m on m.organisation_id = x.organisation_id and m.person_id = x.person_id join public.person p on p.id = x.person_id
    where x.key_print = door.print(web_key) and x.ended_at is null and x.ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if;
  if s.kind <> 'web' or s.signed_with is not null then raise exception 'only_in_our_app'; end if;
  if for_kind = 'web' then raise exception 'not_allowed'; end if;
  insert into public.arrival (id, key_print, person_id, email, email_checked, app, app_name, kind, only_reads, resource, organisation_id, days, signed_with, asked_in)
    values (door.fresh_id('r_'), door.print(key), s.person_id, s.email, false, for_app, for_app_name, for_kind, reads_only, for_resource, s.organisation_id, least(for_days, 365), s.signed_with, s.id);
  return key; end $$;
drop function door.enter_signed(text, text, text, text, text, timestamptz);
create function door.enter_signed(with_key text, its_subject text, its_email text, its_name text, once text, once_until timestamptz, for_agent text, reads_only boolean) returns table (key text, ends_at timestamptz) language plpgsql security definer set search_path = '' as $$
declare k record; who text; which text := door.fresh_id('r_'); begin
  select * into k from public.signing_key x where x.id = with_key and x.ended_at is null for share;
  if not found then raise exception 'not_allowed'; end if;
  if once is not null then insert into public.signed_once values (k.organisation_id, k.id, door.print(once), once_until) on conflict do nothing; if not found then raise exception 'used'; end if; end if;
  perform pg_advisory_xact_lock(hashtextextended(k.organisation_id || ' ' || its_subject, 0));
  select i.person_id into who from public.identity i where i.issuer = 'signed ' || k.organisation_id and i.subject = its_subject;
  if found then update public.person p set name = its_name, email = its_email where p.id = who;
  else
    who := door.fresh_id('u_');
    insert into public.person values (who, its_name, its_email, '#' || substr(md5(who), 1, 6));
    insert into public.identity (issuer, subject, person_id, email) values ('signed ' || k.organisation_id, its_subject, who, its_email);
    insert into public.member (organisation_id, person_id) values (k.organisation_id, who);
  end if;
  if not exists (select from public.member m where m.organisation_id = k.organisation_id and m.person_id = who and m.left_at is null) then raise exception 'left'; end if;
  insert into public.arrival (id, key_print, person_id, email, email_checked, app, app_name, kind, only_reads, organisation_id, days, hours, signed_with)
    values (which, door.print(door.fresh_key('ar_')), who, lower(its_email), false, case when for_agent is null then 'web' else 'key' end, coalesce(for_agent, k.name), case when for_agent is null then 'web' else 'agent' end, for_agent is not null and reads_only, k.organisation_id,
      case when for_agent is null then 0 else 90 end, case when for_agent is null then 1 else 0 end, k.id);
  return query select b.key, b.key_ends_at from door.begin_session(which, null) b; end $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.enter_signed(text, text, text, text, text, timestamptz, text, boolean) from public;
grant execute on function door.enter_signed(text, text, text, text, text, timestamptz, text, boolean) to office_door;
