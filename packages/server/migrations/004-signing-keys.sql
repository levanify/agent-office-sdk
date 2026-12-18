create table signing_key (
  organisation_id text not null default here() references organisation, id text not null unique, name text not null check (name <> '' and length(name) <= 100), algorithm text not null check (algorithm in ('EdDSA', 'ES256', 'RS256')), public_key text not null,
  made_by text not null default me(), made_at timestamptz not null default now(), ended_at timestamptz,
  primary key (organisation_id, id), foreign key (organisation_id, made_by) references member (organisation_id, person_id));
create table signed_once (
  organisation_id text not null, key_id text not null, print text not null, ends_at timestamptz not null,
  primary key (organisation_id, key_id, print), foreign key (organisation_id, key_id) references signing_key (organisation_id, id));
alter table signing_key enable row level security;
alter table signed_once enable row level security;
create policy door on signing_key to office_gate using (true) with check (true);
create policy door on signed_once to office_gate using (true) with check (true);
create policy own on signing_key to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()) and made_by = (select me()));
grant select, update (ended_at) on signing_key to office_gate;
grant select, insert, delete on signed_once to office_gate;
grant select, insert, update (ended_at) on signing_key to office_rows;

alter table arrival add column signed_with text, add column hours integer not null default 0, add foreign key (organisation_id, signed_with) references signing_key (organisation_id, id);
alter table session add column signed_with text, add foreign key (organisation_id, signed_with) references signing_key (organisation_id, id);
create index signed_sessions on session (organisation_id, signed_with) where signed_with is not null;
grant select (signed_with) on session to office_rows;

grant create on schema door to office_gate;
set role office_gate;
create or replace function door.enter(key text) returns door.entered language plpgsql security definer set search_path = '' as $$ declare found_one door.entered; begin
  select s.organisation_id, o.name, s.person_id, p.name, p.colour, s.id, s.app, s.app_name, s.kind, s.only_reads, s.resource, m.administrator and s.signed_with is null, (select generation from public.installation), s.ends_at into found_one
    from public.session s join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id join public.organisation o on o.id = s.organisation_id join public.person p on p.id = s.person_id
    where s.key_print = door.print(key) and s.ended_at is null and s.ends_at > now() and s.key_ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if;
  perform door.open(found_one.organisation_id, found_one.person_id, found_one.session_id); return found_one; end $$;
create or replace function door.begin_session(which text, for_client text) returns table (session_id text, key text, refresh text, key_ends_at timestamptz) language plpgsql security definer set search_path = '' as $$
declare a record; new_key text; new_refresh text; its_end timestamptz; its_id text := door.fresh_id('s_'); begin
  update public.arrival x set used_at = now() where x.id = which and x.used_at is null and x.organisation_id is not null
    and exists (select from public.member m where m.organisation_id = x.organisation_id and m.person_id = x.person_id and m.left_at is null) returning * into a;
  if not found then raise exception 'no_session'; end if;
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
  insert into public.arrival (id, key_print, person_id, email, email_checked, app, app_name, kind, only_reads, resource, organisation_id, days, signed_with)
    values (door.fresh_id('r_'), door.print(key), s.person_id, s.email, false, for_app, for_app_name, for_kind, reads_only, for_resource, s.organisation_id, least(for_days, 365), s.signed_with);
  return key; end $$;

create function door.signing_key(which text) returns table (organisation text, algorithm text, public_key text) language sql stable security definer set search_path = '' as $$
  select k.organisation_id, k.algorithm, k.public_key from public.signing_key k where k.id = which and k.ended_at is null $$;
create function door.enter_signed(with_key text, its_subject text, its_email text, its_name text, once text, once_until timestamptz) returns table (key text, ends_at timestamptz) language plpgsql security definer set search_path = '' as $$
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
    values (which, door.print(door.fresh_key('ar_')), who, lower(its_email), false, 'web', k.name, 'web', false, k.organisation_id, 0, 1, k.id);
  return query select b.key, b.key_ends_at from door.begin_session(which, null) b; end $$;
create or replace function door.enter_with(address_key text) returns door.entered language plpgsql security definer set search_path = '' as $$ declare found_one door.entered; its_org text; its_session text; begin
  select x.organisation_id, x.session_id into its_org, its_session from (select organisation_id, session_id from public.upload where key_print = door.print(address_key) and ends_at > now()
    union all select organisation_id, session_id from public.export where key_print = door.print(address_key) and ends_at > now()) x;
  select s.organisation_id, o.name, s.person_id, p.name, p.colour, s.id, s.app, s.app_name, s.kind, s.only_reads, s.resource, m.administrator and s.signed_with is null, (select generation from public.installation), s.ends_at into found_one
    from public.session s join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id join public.organisation o on o.id = s.organisation_id join public.person p on p.id = s.person_id
    where s.organisation_id = its_org and s.id = its_session and s.ended_at is null and s.ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if;
  perform door.open(found_one.organisation_id, found_one.person_id, found_one.session_id); return found_one; end $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.signing_key(text), door.enter_signed(text, text, text, text, text, timestamptz) from public;
grant execute on function door.signing_key(text), door.enter_signed(text, text, text, text, text, timestamptz) to office_door;
