drop policy mine on approval;
create policy mine on approval as restrictive to office_app using (person_id = (select me())) with check (person_id = (select me()));

drop policy own on signing_key;
create policy own on signing_key to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()));
create policy mine on signing_key as restrictive for insert to office_rows with check (made_by = (select me()));

alter table sent add column request_id text;
drop index sent_at;
create index sent_with_notes on sent (organisation_id, at) where did #> '{body,notes}' is not null;
grant update (did) on sent to office_work;

create table single_use (print text primary key, kind text not null, sealed text not null, ends_at timestamptz not null);
create index single_use_ends on single_use (ends_at);
alter table single_use enable row level security;
create policy door on single_use to office_gate using (true) with check (true);
grant select, insert, delete on single_use to office_gate;

delete from job where what in ('empty the bin', 'close old drafts') and done_at is null and taken_until is null;

grant update (email) on identity to office_gate;
grant create on schema door to office_gate;
set role office_gate;
create function door.keep_once(its_print text, its_kind text, its_content text, seconds integer) returns void language sql security definer set search_path = '' as $$
  insert into public.single_use values (its_print, its_kind, its_content, now() + make_interval(secs => seconds)) $$;
create function door.take_once(its_print text, its_kind text) returns table (sealed text) language sql security definer set search_path = '' as $$
  with taken as (delete from public.single_use x where x.print = its_print and x.kind = its_kind returning x.sealed, x.ends_at) select t.sealed from taken t where t.ends_at > now() $$;

create function door.has_administrator(org text) returns boolean language sql stable security definer set search_path = '' as $$
  select exists (select from public.member m join public.identity i on i.person_id = m.person_id and i.issuer not like 'signed %' where m.organisation_id = org and m.administrator and m.left_at is null) $$;
create function door.keep_administrator() returns trigger language plpgsql security definer set search_path = '' as $$ begin
  perform pg_advisory_xact_lock(hashtextextended('administrators of ' || new.organisation_id, 0));
  if not (select door.has_administrator(new.organisation_id)) then raise exception 'last_administrator'; end if; return null; end $$;

create or replace function door.accept_invite(arrival_key text, invite_key text) returns text language plpgsql security definer set search_path = '' as $$ declare a record; i record; begin
  select * into a from public.arrival x where x.key_print = door.print(arrival_key) and x.used_at is null and x.ends_at > now();
  if not found then raise exception 'no_session'; end if;
  select * into i from public.invite x where x.key_print = door.print(invite_key) and x.used_at is null and x.ends_at > now() for update;
  if not found or not a.email_checked or i.email <> a.email then raise exception 'not_found'; end if;
  insert into public.member as m (organisation_id, person_id, administrator) values (i.organisation_id, a.person_id, i.administrator)
    on conflict (organisation_id, person_id) do update set left_at = null, joined_at = case when m.left_at is null then m.joined_at else now() end, administrator = excluded.administrator or m.administrator and m.left_at is null;
  update public.invite set used_by = a.person_id, used_at = now(), used_issuer = (select string_agg(distinct d.issuer, ', ') from public.identity d where d.person_id = a.person_id) where organisation_id = i.organisation_id and id = i.id;
  return i.organisation_id; end $$;
create or replace function door.arrive(from_issuer text, its_subject text, its_email text, checked boolean, its_name text, for_app text, for_app_name text) returns text language plpgsql security definer set search_path = '' as $$
declare who text; key text := door.fresh_key('ar_'); begin
  select person_id into who from public.identity where issuer = from_issuer and subject = its_subject;
  if not found then
    who := door.fresh_id('u_');
    insert into public.person values (who, its_name, its_email, '#' || substr(md5(who), 1, 6));
    insert into public.identity (issuer, subject, person_id, email) values (from_issuer, its_subject, who, its_email);
  elsif checked and its_email <> '' then
    update public.identity i set email = its_email where i.issuer = from_issuer and i.subject = its_subject and lower(i.email) <> lower(its_email);
    if found then update public.person p set email = its_email where p.id = who; end if;
  end if;
  insert into public.arrival (id, key_print, person_id, email, email_checked, app, app_name, kind, only_reads) values (door.fresh_id('r_'), door.print(key), who, lower(its_email), checked, for_app, for_app_name, 'web', false);
  return key; end $$;

create or replace function door.clean_up() returns void language plpgsql security definer set search_path = '' as $$ begin
  if not pg_try_advisory_xact_lock(hashtext('office clean up')) then return; end if;
  delete from public.single_use where ends_at < now();
  delete from public.code where ends_at < now() - interval '1 day';
  delete from public.arrival a where a.ends_at < now() - interval '1 day' and not exists (select from public.code c where c.arrival_id = a.id);
  delete from public.signed_once where ends_at < now() - interval '1 hour';
  delete from public.invite where used_at is null and ends_at < now() - interval '30 days';
  delete from public.session s where coalesce(s.ended_at, s.ends_at) < now() - interval '30 days'
    and not exists (select from public.request x where x.organisation_id = s.organisation_id and x.session_id = s.id) and not exists (select from public.change x where x.organisation_id = s.organisation_id and x.session_id = s.id)
    and not exists (select from public.approval x where x.organisation_id = s.organisation_id and x.session_id = s.id) and not exists (select from public.access_change x where x.organisation_id = s.organisation_id and x.session_id = s.id)
    and not exists (select from public.upload x where x.organisation_id = s.organisation_id and x.session_id = s.id) and not exists (select from public.export x where x.organisation_id = s.organisation_id and x.session_id = s.id)
    and not exists (select from public.job x where x.organisation_id = s.organisation_id and x.session_id = s.id);
  delete from public.client c where c.made_at < now() - interval '90 days' and not exists (select from public.session s where s.client_id = c.id) and not exists (select from public.code x where x.client_id = c.id);
  insert into public.job (organisation_id, id, what, due_at) select o.id, door.fresh_id('j_'), w.what, now() + w.later from public.organisation o,
    (values ('clean up', interval '0'), ('empty the bin', interval '0'), ('close old drafts', interval '0'), ('remove lost files', interval '1 day')) w (what, later) on conflict do nothing;
end $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.keep_once(text, text, text, integer), door.take_once(text, text), door.has_administrator(text), door.keep_administrator() from public;
grant execute on function door.keep_once(text, text, text, integer), door.take_once(text, text) to office_door;
grant execute on function door.has_administrator(text), door.keep_administrator() to current_user;
create trigger keep_administrator after update on member for each row when (old.administrator and old.left_at is null and not (new.administrator and new.left_at is null)) execute function door.keep_administrator();
