alter table organisation add column closed_at timestamptz, add column closed_for text check (closed_for in ('asked', 'ended', 'copying', 'moved', 'arriving', 'deleting')), add check ((closed_at is null) = (closed_for is null));
alter table plan add column first_letter_at timestamptz, add column last_letter_at timestamptz;
alter table job drop constraint job_check;
alter table job add check ((session_id is null) = (what in ('refresh links', 'refresh search', 'empty the bin', 'save a snapshot', 'close old drafts', 'clean up', 'remove lost files', 'look at the organisation')));
grant update (closed_at, closed_for) on organisation to office_gate;
grant update (due_at) on job to office_gate;
grant select (organisation_id, gone, gone_at), update (gone_at) on artifact to office_gate;
grant select (organisation_id, gone, gone_at), update (gone_at) on folder to office_gate;
create policy door on folder to office_gate using (true) with check (true);

grant create on schema door to office_gate;
set role office_gate;
create function door.only_if_open(org text) returns void language plpgsql security definer set search_path = '' as $$ declare why text; begin
  perform pg_advisory_xact_lock_shared(hashtextextended('open ' || org, 0));
  select o.closed_for into why from public.organisation o where o.id = org;
  if why = 'copying' then raise exception 'moving'; elsif why is not null then raise exception 'no_session'; end if; end $$;
create function door.keep_closed() returns trigger language plpgsql security definer set search_path = '' as $$ begin perform door.only_if_open(new.organisation_id); return null; end $$;

create or replace function door.enter(key text) returns door.entered language plpgsql security definer set search_path = '' as $$ declare found_one door.entered; begin
  select s.organisation_id, o.name, s.person_id, p.name, p.colour, s.id, s.app, s.app_name, s.kind, s.only_reads, s.resource, m.administrator and s.signed_with is null, (select generation from public.installation), s.ends_at, l.name, l.ends_at, l.requests into found_one
    from public.session s join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id join public.organisation o on o.id = s.organisation_id join public.person p on p.id = s.person_id left join public.plan l on l.organisation_id = s.organisation_id
    where s.key_print = door.print(key) and s.ended_at is null and s.ends_at > now() and s.key_ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if;
  perform door.only_if_open(found_one.organisation_id);
  perform door.open(found_one.organisation_id, found_one.person_id, found_one.session_id); return found_one; end $$;
create or replace function door.enter_with(address_key text) returns door.entered language plpgsql security definer set search_path = '' as $$ declare found_one door.entered; its_org text; its_session text; begin
  select x.organisation_id, x.session_id into its_org, its_session from (select organisation_id, session_id from public.upload where key_print = door.print(address_key) and ends_at > now()
    union all select organisation_id, session_id from public.export where key_print = door.print(address_key) and ends_at > now()) x;
  select s.organisation_id, o.name, s.person_id, p.name, p.colour, s.id, s.app, s.app_name, s.kind, s.only_reads, s.resource, m.administrator and s.signed_with is null, (select generation from public.installation), s.ends_at, l.name, l.ends_at, l.requests into found_one
    from public.session s join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id join public.organisation o on o.id = s.organisation_id join public.person p on p.id = s.person_id left join public.plan l on l.organisation_id = s.organisation_id
    where s.organisation_id = its_org and s.id = its_session and s.ended_at is null and s.ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if;
  perform door.only_if_open(found_one.organisation_id);
  perform door.open(found_one.organisation_id, found_one.person_id, found_one.session_id); return found_one; end $$;
create or replace function door.organisations_of(arrival_key text) returns table (id text, name text) language sql stable security definer set search_path = '' as $$
  select o.id, o.name from public.arrival a join public.member m on m.person_id = a.person_id and m.left_at is null join public.organisation o on o.id = m.organisation_id
  where a.key_print = door.print(arrival_key) and a.used_at is null and a.ends_at > now() and a.organisation_id is null and o.closed_at is null order by o.name $$;
create function door.closed_of(arrival_key text) returns table (id text, name text, closed_for text, closed_at timestamptz, administrator boolean) language sql stable security definer set search_path = '' as $$
  select o.id, o.name, o.closed_for, o.closed_at, m.administrator from public.arrival a join public.member m on m.person_id = a.person_id and m.left_at is null join public.organisation o on o.id = m.organisation_id
  where a.key_print = door.print(arrival_key) and a.used_at is null and a.ends_at > now() and a.organisation_id is null and o.closed_for in ('asked', 'ended', 'copying', 'moved') order by o.name $$;

create or replace function door.next_job(kinds text[]) returns table (id text, what text, about text, asked jsonb, claim text, organisation_id text, session_id text) language plpgsql security definer set search_path = '' as $$ declare j record; its_claim text := door.fresh_id('k_'); begin loop
  select * into j from public.job x where x.done_at is null and x.due_at <= now() and (x.taken_until is null or x.taken_until < now()) and x.what = any (kinds)
    and (x.what = 'look at the organisation' or exists (select from public.organisation o where o.id = x.organisation_id and o.closed_at is null)) order by x.due_at limit 1 for update skip locked;
  if not found then return; end if;
  if j.tries < 5 and (j.session_id is null or door.holds(j.organisation_id, j.session_id) is not null) then
    update public.job x set taken_until = now() + interval '5 minutes', claim = its_claim, tries = x.tries + 1 where x.organisation_id = j.organisation_id and x.id = j.id;
    perform door.open(j.organisation_id, coalesce(door.holds(j.organisation_id, j.session_id), ''), coalesce(j.session_id, ''));
    return query select j.id, j.what, j.about, j.asked, its_claim, j.organisation_id, j.session_id; return;
  end if;
  update public.job x set done_at = now(), dropped = true where x.organisation_id = j.organisation_id and x.id = j.id; end loop; end $$;
create or replace function door.go_on(org text, which text, its_claim text) returns void language plpgsql security definer set search_path = '' as $$ declare j record; begin
  select * into j from public.job x where x.organisation_id = org and x.id = which and x.claim = its_claim and x.done_at is null and x.taken_until > now();
  if not found or (j.session_id is not null and door.holds(org, j.session_id) is null) then raise exception 'no_session'; end if;
  if j.what <> 'look at the organisation' then perform door.only_if_open(org); end if;
  perform door.open(org, coalesce(door.holds(org, j.session_id), ''), coalesce(j.session_id, '')); end $$;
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
  delete from public.agent_work where day < current_date - 30;
  delete from public.service_work where day < current_date - 30;
  insert into public.job (organisation_id, id, what, due_at) select o.id, door.fresh_id('j_'), w.what, now() + w.later from public.organisation o,
    (values ('clean up', interval '0'), ('empty the bin', interval '0'), ('close old drafts', interval '0'), ('remove lost files', interval '1 day')) w (what, later) where o.closed_at is null on conflict do nothing;
  insert into public.job (organisation_id, id, what, due_at) select o.id, door.fresh_id('j_'), 'look at the organisation', now() + case o.closed_for when 'deleting' then interval '0' else interval '1 day' end
    from public.organisation o left join public.plan l on l.organisation_id = o.id where l.organisation_id is not null or o.closed_at is not null on conflict do nothing;
end $$;
drop function door.forget_old_work();

create function door.ask_to_look(org text) returns void language sql security definer set search_path = '' as $$
  insert into public.job as j (organisation_id, id, what, due_at) select o.id, door.fresh_id('j_'), 'look at the organisation', now() from public.organisation o where o.id = org
    on conflict (organisation_id, what, about) where done_at is null and taken_until is null and session_id is null do update set due_at = least(j.due_at, excluded.due_at) $$;
create function door.alone_with(org text) returns void language sql security definer set search_path = '' as $$ select pg_advisory_xact_lock(hashtextextended('life ' || org, 0)) $$;
create function door.hold_organisation() returns table (name text, closed_at timestamptz, closed_for text, plan text, waits boolean, ends_at timestamptz, first_letter_at timestamptz, last_letter_at timestamptz) language plpgsql security definer set search_path = '' as $$
declare org text := (door.context())[1]; begin
  perform door.alone_with(org);
  return query select o.name, o.closed_at, o.closed_for, l.name, l.waits, l.ends_at, l.first_letter_at, l.last_letter_at from public.organisation o left join public.plan l on l.organisation_id = o.id where o.id = org; end $$;
create or replace function door.put_plan(org text, its_name text, its_files integer, its_people integer, its_agent_work integer, its_requests integer, its_waits boolean, its_end timestamptz) returns void language sql security definer set search_path = '' as $$
  insert into public.plan values (org, its_name, its_files, its_people, its_agent_work, its_requests, its_waits, its_end)
    on conflict (organisation_id) do update set name = its_name, files = its_files, people = its_people, agent_work = its_agent_work, requests = its_requests, waits = its_waits, ends_at = its_end, first_letter_at = null, last_letter_at = null $$;
create function door.end_plan(at timestamptz) returns void language sql security definer set search_path = '' as $$ update public.plan set ends_at = at where organisation_id = (door.context())[1] and ends_at is null $$;
create function door.note_letter(which text, at timestamptz) returns void language sql security definer set search_path = '' as $$
  update public.plan set first_letter_at = case which when 'first' then at else first_letter_at end, last_letter_at = case which when 'last' then at else last_letter_at end where organisation_id = (door.context())[1] $$;
create function door.close_organisation(why text, at timestamptz) returns void language plpgsql security definer set search_path = '' as $$ begin
  update public.organisation set closed_at = at, closed_for = why where id = (door.context())[1] and closed_at is null;
  if not found then raise exception 'changed_since'; end if; end $$;
create function door.reopen(org text, at timestamptz) returns void language plpgsql security definer set search_path = '' as $$ declare since timestamptz; begin
  select o.closed_at into since from public.organisation o where o.id = org and o.closed_for <> 'deleting' for update;
  if not found then raise exception 'not_found'; end if;
  update public.artifact set gone_at = gone_at + (at - since) where organisation_id = org and gone and gone_at is not null;
  update public.folder set gone_at = gone_at + (at - since) where organisation_id = org and gone and gone_at is not null;
  update public.organisation set closed_at = null, closed_for = null where id = org; end $$;
create function door.ask_to_delete(at timestamptz) returns void language plpgsql security definer set search_path = '' as $$ declare c text[] := door.context(); begin
  if not exists (select from public.session s join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id where s.organisation_id = c[1] and s.id = c[3] and s.kind = 'web' and s.signed_with is null and m.administrator and m.left_at is null) then raise exception 'not_allowed'; end if;
  perform door.close_organisation('asked', at);
  perform door.ask_to_look(c[1]); end $$;
create function door.bring_back(arrival_key text, org text, at timestamptz) returns void language plpgsql security definer set search_path = '' as $$ begin
  perform door.alone_with(org);
  if not exists (select from public.arrival a join public.member m on m.person_id = a.person_id join public.organisation o on o.id = m.organisation_id where a.key_print = door.print(arrival_key) and a.used_at is null and a.ends_at > now() and a.organisation_id is null
    and o.id = org and m.administrator and m.left_at is null and o.closed_for = 'asked' and o.closed_at > at - interval '30 days') then raise exception 'not_found'; end if;
  perform door.reopen(org, at);
  perform door.ask_to_look(org); end $$;
create function door.close_again(org text, why text, at timestamptz) returns void language plpgsql security definer set search_path = '' as $$ begin
  perform door.alone_with(org);
  update public.organisation set closed_at = at, closed_for = why where id = org and closed_for is distinct from why and closed_for is distinct from 'deleting';
  if found then perform door.ask_to_look(org); end if; end $$;
create function door.begin_deleting(at timestamptz) returns void language plpgsql security definer set search_path = '' as $$ begin
  update public.organisation set closed_for = 'deleting' where id = (door.context())[1] and closed_for in ('asked', 'ended', 'moved') and closed_at <= at - interval '30 days';
  if not found then raise exception 'changed_since'; end if; end $$;
reset role;
revoke create on schema door from office_gate;

create function door.delete_organisation() returns void language plpgsql security definer set search_path = '' as $$
declare org text := (door.context())[1]; people text[]; done oid[] := '{}'; next oid; begin
  if not exists (select from public.organisation o where o.id = org and o.closed_for = 'deleting') then raise exception 'not_allowed'; end if;
  select coalesce(array_agg(m.person_id), '{}') into people from public.member m where m.organisation_id = org and not exists (select from public.member o where o.person_id = m.person_id and o.organisation_id <> org);
  delete from public.code c using public.arrival a where a.id = c.arrival_id and (a.organisation_id = org or a.person_id = any (people));
  loop
    select c.oid into next from pg_catalog.pg_class c join pg_catalog.pg_attribute a on a.attrelid = c.oid and a.attname = 'organisation_id' and not a.attisdropped
      where c.relkind = 'r' and c.relnamespace = 'public'::regnamespace and c.oid <> all (done)
        and not exists (select from pg_catalog.pg_constraint k join pg_catalog.pg_attribute b on b.attrelid = k.conrelid and b.attname = 'organisation_id' where k.contype = 'f' and k.confrelid = c.oid and k.conrelid <> c.oid and k.conrelid <> all (done)) limit 1;
    exit when next is null;
    execute format('delete from %s where organisation_id = $1', next::regclass) using org;
    done := done || next;
  end loop;
  delete from public.organisation o where o.id = org;
  delete from public.arrival a where a.person_id = any (people);
  delete from public.password w using public.identity i where i.issuer = 'local' and i.subject = w.subject and i.person_id = any (people);
  delete from public.identity i where i.person_id = any (people) or i.issuer = 'signed ' || org;
  delete from public.person p where p.id = any (people); end $$;

revoke all on function door.only_if_open(text), door.keep_closed(), door.closed_of(text), door.ask_to_look(text), door.alone_with(text), door.hold_organisation(), door.end_plan(timestamptz), door.note_letter(text, timestamptz), door.close_organisation(text, timestamptz),
  door.reopen(text, timestamptz), door.ask_to_delete(timestamptz), door.bring_back(text, text, timestamptz), door.begin_deleting(timestamptz), door.close_again(text, text, timestamptz), door.delete_organisation() from public;
grant execute on function door.close_again(text, text, timestamptz), door.closed_of(text), door.ask_to_look(text), door.bring_back(text, text, timestamptz) to office_door;
grant execute on function door.ask_to_delete(timestamptz) to office_app;
grant execute on function door.hold_organisation(), door.end_plan(timestamptz), door.note_letter(text, timestamptz), door.close_organisation(text, timestamptz), door.reopen(text, timestamptz), door.begin_deleting(timestamptz), door.delete_organisation() to office_work;
create trigger keep_closed after insert or update on member for each row execute function door.keep_closed();
create trigger keep_closed after insert or update of key_print on session for each row execute function door.keep_closed();
create trigger keep_closed after insert or update of organisation_id on arrival for each row when (new.organisation_id is not null) execute function door.keep_closed();
