do $$ begin
  if exists (select from organisation) then raise exception 'It holds accounts of an earlier version. People come from Agent Access now, so begin with an empty database'; end if; end $$;

drop function door.accept_invite, door.arrive, door.arrived, door.ask_for, door.begin_session, door.choose, door.client_of, door.closed_of, door.end_refresh, door.enter, door.enter_signed, door.enter_with,
  door.first_for_a_while, door.first_key, door.found_organisation, door.has_account, door.holds, door.invitation, door.invite_stands, door.know_client, door.make_code, door.organisations_of, door.password_of,
  door.refresh, door.register_client, door.set_password, door.sign_up, door.signing_key, door.start, door.use_code, door.bring_back, door.next_job, door.go_on, door.put_plan, door.plan_and_use;
drop type door.entered;
drop trigger keep_administrator on member;
drop trigger keep_people_within on member;
drop trigger keep_people_within_again on member;
drop trigger taken on member;
drop trigger told on member;
drop trigger keep_closed on session;
drop trigger told on session;

drop policy own on job;
drop index job_once;
alter table job drop column session_id;
create unique index job_once on job (organisation_id, what, about) where done_at is null and taken_until is null;
create policy own on job to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()));

drop function my_grants cascade;
drop function readers cascade;
drop function session_stands cascade;
create table principal (organisation_id text not null default here() references organisation (id) on delete cascade, id text not null, kind text not null check (kind in ('person', 'group', 'organization', 'invite')), name text not null, primary key (organisation_id, id));
alter table principal enable row level security;
create policy own on principal for select to office_rows using (organisation_id = (select here()));
create policy door on principal to office_gate using (true) with check (true);
grant select on principal to office_rows;
grant select, insert, update, delete on principal to office_gate;
alter table "grant" drop column person_id cascade, drop column team_id cascade, drop column everyone cascade, add column principal text not null, add foreign key (organisation_id, principal) references principal (organisation_id, id);
create unique index one_grant on "grant" (organisation_id, coalesce(workspace_id, artifact_id), principal);
create index grant_to on "grant" (organisation_id, principal);

alter table session drop column signed_with, drop column resource, drop column client_id, drop column key_print, drop column key_ends_at, drop column refresh_print, drop column old_refresh_print, drop column ends_at, drop column ended_at,
  add column principals text[] not null default '{}', add column heard_at timestamptz not null default now(), drop constraint session_kind_check, add check (kind in ('web', 'agent'));
alter table member drop column left_at, add column principals text[] not null default '{}';
create index member_principals on member using gin (principals);
create trigger told after update of principals, administrator on member for each row when (not old.principals <@ new.principals or old.administrator and not new.administrator) execute function door.tell_servers('organisation_id');
alter table person drop column email;
alter table plan drop column people;
revoke insert, update, delete on member, session from office_rows;
drop table code, arrival, invite, password, identity, first_use, signed_once, team_member, team, signing_key, client;
drop function door.keep_administrator, door.has_administrator, door.keep_people_within, door.member_taken, door.team_member_taken, door.key_taken;

grant update (name) on organisation to office_gate;
grant select on "grant" to office_gate;
create policy door on "grant" for select to office_gate using (true);
grant select (workspace_id, restricted) on artifact to office_gate;

drop function door.open;
drop function door.proof cascade;
create or replace function door.proof(org text, who text, session text, own text, principals jsonb) returns text language sql stable security definer set search_path = '' as $$
  select encode(sha256(convert_to(jsonb_build_array(value, org, who, session, own, principals, pg_backend_pid(), transaction_timestamp())::text, 'UTF8')), 'hex') from door.secret $$;
create or replace function door.context() returns text[] language sql stable security definer set search_path = '' as $$
  select array[c ->> 0, nullif(c ->> 1, ''), nullif(c ->> 2, ''), nullif(c ->> 3, '')] from (select nullif(current_setting('office.context', true), '')::jsonb as c) x where c ->> 5 = door.proof(c ->> 0, c ->> 1, c ->> 2, c ->> 3, c -> 4) $$;
create function door.principals() returns text[] language sql stable security definer set search_path = '' as $$
  select array(select jsonb_array_elements_text(c -> 4)) from (select nullif(current_setting('office.context', true), '')::jsonb as c) x where c ->> 5 = door.proof(c ->> 0, c ->> 1, c ->> 2, c ->> 3, c -> 4) $$;
create function door.own() returns text language sql stable security definer set search_path = '' as $$ select (door.context())[4] $$;
create function door.open(org text, who text, session text, own text, principals text[]) returns void language sql security definer set search_path = '' as $$
  select set_config('office.context', jsonb_build_array(org, who, session, own, to_jsonb(principals), door.proof(org, who, session, own, to_jsonb(principals)))::text, true) $$;

create type door.entered as (organisation_id text, organisation text, person_id text, person text, colour text, session_id text, app text, app_name text, kind text, only_reads boolean, administrator boolean, own text, generation text, is_new boolean, plan text, plan_ends_at timestamptz, requests integer);
create function door.enter(org text, called text, belongs boolean, who text, who_called text, its_own text, its_principals text[], for_app text, for_app_name text, for_kind text, reads_only boolean, leads boolean) returns door.entered language plpgsql security definer set search_path = '' as $$
declare found_one door.entered; first boolean := false; shared text[]; its_session text := 's_' || left(encode(sha256(convert_to(jsonb_build_array(org, who, for_kind, for_app)::text, 'UTF8')), 'hex'), 32); begin
  if not belongs and not exists (select from public."grant" g where g.organisation_id = org and g.principal = any (its_principals)) then raise exception 'no_session'; end if;
  perform door.only_if_open(org);
  select coalesce(array_agg(distinct p order by p), '{}') into shared from unnest(its_principals) p where p = its_own or p = 'organization:' || org or exists (select from public."grant" g where g.organisation_id = org and g.principal = p);
  if belongs then
    if not exists (select from public.organisation o where o.id = org) then insert into public.organisation (id, name) values (org, called) on conflict do nothing; first := found; end if;
    update public.organisation o set name = called where o.id = org and o.name <> called;
  end if;
  insert into public.principal as p (organisation_id, id, kind, name) select org, its_own, 'person', who_called where not exists (select from public.principal x where x.organisation_id = org and x.id = its_own and x.name = who_called) on conflict (organisation_id, id) do update set name = excluded.name;
  insert into public.person as p (id, name, colour) select who, who_called, door.colour_of(who) where not exists (select from public.person x where x.id = who and x.name = who_called) on conflict (id) do update set name = excluded.name;
  if for_kind = 'web' then
    insert into public.member as m (organisation_id, person_id, administrator, principals) select org, who, leads, shared
      where not exists (select from public.member x where x.organisation_id = org and x.person_id = who and x.administrator = leads and x.principals = shared)
      on conflict (organisation_id, person_id) do update set administrator = excluded.administrator, principals = excluded.principals;
  else
    insert into public.member (organisation_id, person_id, principals) select org, who, shared where not exists (select from public.member x where x.organisation_id = org and x.person_id = who) on conflict do nothing;
  end if;
  insert into public.session as s (organisation_id, id, person_id, app, app_name, kind, only_reads, principals) select org, its_session, who, for_app, for_app_name, for_kind, reads_only, its_principals
    where not exists (select from public.session x where x.organisation_id = org and x.id = its_session and x.app_name = for_app_name and x.only_reads = reads_only and x.principals = its_principals and x.heard_at > now() - interval '5 minutes')
    on conflict (organisation_id, id) do update set app_name = excluded.app_name, only_reads = excluded.only_reads, principals = excluded.principals, heard_at = now();
  perform door.open(org, who, its_session, its_own, its_principals);
  select o.id, o.name, p.id, p.name, p.colour, its_session, for_app, for_app_name, for_kind, reads_only, leads, its_own, (select i.generation from public.installation i), first, l.name, l.ends_at, l.requests into found_one
    from public.organisation o join public.person p on p.id = who left join public.plan l on l.organisation_id = o.id where o.id = org;
  return found_one; end $$;
create function door.behind_address(address_key text) returns table (organisation_id text, organisation text, person_id text, person text, app text, app_name text, kind text, only_reads boolean, principals text[], administrator boolean, heard_at timestamptz, is_recent boolean) language sql stable security definer set search_path = '' as $$
  select s.organisation_id, o.name, s.person_id, p.name, s.app, s.app_name, s.kind, s.only_reads, s.principals, coalesce(m.administrator, false), s.heard_at, s.heard_at > now() - interval '1 hour' from (select u.organisation_id, u.session_id from public.upload u where u.key_print = door.print(address_key) and u.ends_at > now()
    union all select e.organisation_id, e.session_id from public.export e where e.key_print = door.print(address_key) and e.ends_at > now()) x
    join public.session s on s.organisation_id = x.organisation_id and s.id = x.session_id join public.organisation o on o.id = s.organisation_id join public.person p on p.id = s.person_id left join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id $$;
create function door.shared_from(its_principals text[]) returns table (id text, name text) language sql stable security definer set search_path = '' as $$
  select o.id, o.name from public.organisation o where o.id in (select g.organisation_id from public."grant" g where g.principal = any (its_principals)) order by o.name, o.id $$;
create function door.holds_file(which text, its_principals text[]) returns table (id text) language sql stable security definer set search_path = '' as $$
  select a.organisation_id from public.artifact a where a.id = which and exists (select from public."grant" g where g.organisation_id = a.organisation_id and g.principal = any (its_principals) and (g.artifact_id = a.id or (g.workspace_id = a.workspace_id and not a.restricted))) $$;
create function door.asks_about(org text) returns table (principal text) language sql stable security definer set search_path = '' as $$
  select 'organization:' || org union select g.principal from public."grant" g where g.organisation_id = org $$;
create function door.hear(org text, its_principal text, its_kind text, called text, people jsonb, is_whole boolean) returns void language plpgsql security definer set search_path = '' as $$ begin
  perform pg_advisory_xact_lock(hashtextextended('people of ' || org, 0));
  if not exists (select from public.organisation o where o.id = org and o.closed_at is null) then return; end if;
  if called is not null then insert into public.principal as p (organisation_id, id, kind, name) values (org, its_principal, its_kind, called) on conflict (organisation_id, id) do update set name = excluded.name where p.name <> excluded.name; end if;
  insert into public.person as p (id, name, colour) select x.id, x.name, door.colour_of(x.id) from jsonb_to_recordset(people) x (id text, name text) order by x.id on conflict (id) do update set name = excluded.name where p.name <> excluded.name;
  insert into public.member as m (organisation_id, person_id, principals) select org, x.id, array[its_principal] from jsonb_to_recordset(people) x (id text) order by x.id
    on conflict (organisation_id, person_id) do update set principals = array(select distinct q from unnest(m.principals || its_principal) q order by q) where not its_principal = any (m.principals);
  if is_whole then update public.member m set principals = array_remove(m.principals, its_principal) where m.organisation_id = org and m.principals @> array[its_principal] and not exists (select from jsonb_to_recordset(people) x (id text) where x.id = m.person_id); end if; end $$;

create function my_grants() returns table (workspace_id text, artifact_id text, role integer) language sql stable as $$
  select g.workspace_id, g.artifact_id, g.role from "grant" g where g.principal = any ((select door.principals())::text[]) $$;
create function readers(which text) returns table (person_id text, role integer) language sql stable as $$
  select m.person_id, max(g.role) from artifact a join "grant" g on g.artifact_id = a.id or (g.workspace_id = a.workspace_id and not a.restricted) join member m on m.principals @> array[g.principal] where a.id = which group by m.person_id $$;
create function session_stands(which text) returns boolean language sql stable as $$
  select exists (select from session s join member m on m.person_id = s.person_id where s.id = which and m.principals <> '{}') $$;
create or replace function add_file(w text, file text, its_type text, called text, into_folder text, alone boolean, origin text, change text, request text) returns bigint language plpgsql as $$ begin perform hold(w);
  insert into artifact (workspace_id, id, type, title, gone, restricted, made_by, made_in, first_from) values (w, file, its_type, called, true, alone, me(), request, origin);
  insert into "grant" (id, artifact_id, principal, role, made) values ('g_' || replace(gen_random_uuid()::text, '-', ''), file, door.own(), 4, true);
  return put(w, array[('artifact', file, into_folder, called, false)::item], 0, change, request, null, 'Made ' || called); end $$;

create or replace function door.grant_taken() returns trigger language plpgsql security definer set search_path = '' as $$ declare its_about text := coalesce(old.workspace_id, old.artifact_id); begin
  if tg_op = 'UPDATE' then if new.role < old.role then perform door.note_taken(old.organisation_id, 'role', its_about, old.principal, new.role); end if;
  elsif old.artifact_id is null or exists (select from public.artifact a where a.organisation_id = old.organisation_id and a.id = old.artifact_id) then perform door.note_taken(old.organisation_id, 'grant', its_about, old.principal, null); end if;
  return null; end $$;
create or replace function door.ask_to_look(org text) returns void language sql security definer set search_path = '' as $$
  insert into public.job as j (organisation_id, id, what, due_at) select o.id, door.fresh_id('j_'), 'look at the organisation', now() from public.organisation o where o.id = org
    on conflict (organisation_id, what, about) where done_at is null and taken_until is null do update set due_at = least(j.due_at, excluded.due_at) $$;
create or replace function door.ask_to_delete(at timestamptz) returns void language plpgsql security definer set search_path = '' as $$ declare c text[] := door.context(); begin
  if not exists (select from public.member m join public.session s on s.organisation_id = m.organisation_id and s.person_id = m.person_id where m.organisation_id = c[1] and s.id = c[3] and s.kind = 'web' and m.administrator) then raise exception 'not_allowed'; end if;
  perform door.close_organisation('asked', at);
  update public.organisation set closed_by = c[2] where id = c[1];
  perform door.ask_to_look(c[1]); end $$;
create function door.closed(org text) returns table (id text, name text, closed_for text, closed_at timestamptz, closed_by text) language sql stable security definer set search_path = '' as $$
  select o.id, o.name, o.closed_for, o.closed_at, door.who_closed(o.id) from public.organisation o where o.id = org and o.closed_for is not null $$;
create function door.bring_back(org text, at timestamptz) returns void language plpgsql security definer set search_path = '' as $$ begin
  perform door.alone_with(org);
  if not exists (select from public.organisation o where o.id = org and o.closed_for = 'asked' and o.closed_at > at - interval '30 days') then raise exception 'not_found'; end if;
  perform door.reopen(org, at);
  perform door.ask_to_look(org); end $$;

create function door.next_job(kinds text[]) returns table (id text, what text, about text, asked jsonb, claim text, organisation_id text) language plpgsql security definer set search_path = '' as $$ declare j record; whose text; its_claim text := door.fresh_id('k_'); begin
  for whose in select o.id from public.organisation o where exists (select from public.job x where x.organisation_id = o.id and x.done_at is null and x.due_at <= now() and (x.taken_until is null or x.taken_until < now()) and x.what = any (kinds) and (x.what = 'look at the organisation' or o.closed_at is null))
    order by (select max(x.taken_until) from public.job x where x.organisation_id = o.id) nulls first, o.id
  loop loop
    select * into j from public.job x where x.organisation_id = whose and x.done_at is null and x.due_at <= now() and (x.taken_until is null or x.taken_until < now()) and x.what = any (kinds)
      and (x.what = 'look at the organisation' or exists (select from public.organisation o where o.id = whose and o.closed_at is null)) order by x.due_at limit 1 for update skip locked;
    exit when not found;
    if j.tries < 5 then
      update public.job x set taken_until = now() + interval '5 minutes', claim = its_claim, tries = x.tries + 1 where x.organisation_id = j.organisation_id and x.id = j.id;
      return query select j.id, j.what, j.about, j.asked, its_claim, j.organisation_id; return;
    end if;
    update public.job x set done_at = now(), dropped = true where x.organisation_id = j.organisation_id and x.id = j.id;
  end loop; end loop;
end $$;
create function door.go_on(org text, which text, its_claim text) returns void language plpgsql security definer set search_path = '' as $$ declare j record; begin
  select * into j from public.job x where x.organisation_id = org and x.id = which and x.claim = its_claim and x.done_at is null and x.taken_until > now();
  if not found then raise exception 'no_session'; end if;
  if j.what <> 'look at the organisation' then perform door.only_if_open(org); end if;
  perform door.open(org, '', '', '', '{}'); end $$;
create or replace function door.clean_up() returns void language plpgsql security definer set search_path = '' as $$ begin
  if not pg_try_advisory_xact_lock(hashtext('office clean up')) then return; end if;
  delete from public.single_use where ends_at < now();
  delete from public.session s where s.heard_at < now() - interval '30 days'
    and not exists (select from public.request x where x.organisation_id = s.organisation_id and x.session_id = s.id) and not exists (select from public.change x where x.organisation_id = s.organisation_id and x.session_id = s.id)
    and not exists (select from public.approval x where x.organisation_id = s.organisation_id and x.session_id = s.id) and not exists (select from public.access_change x where x.organisation_id = s.organisation_id and x.session_id = s.id)
    and not exists (select from public.upload x where x.organisation_id = s.organisation_id and x.session_id = s.id) and not exists (select from public.export x where x.organisation_id = s.organisation_id and x.session_id = s.id);
  delete from public.agent_work where day < current_date - 30;
  delete from public.service_work where day < current_date - 30;
  insert into public.job (organisation_id, id, what, due_at) select o.id, door.fresh_id('j_'), w.what, now() + w.later from public.organisation o,
    (values ('clean up', interval '0'), ('empty the bin', interval '0'), ('close old drafts', interval '0'), ('remove lost files', interval '1 day')) w (what, later) where o.closed_at is null on conflict do nothing;
  insert into public.job (organisation_id, id, what, due_at) select o.id, door.fresh_id('j_'), 'look at the organisation', now() + case o.closed_for when 'deleting' then interval '0' else interval '1 day' end
    from public.organisation o left join public.plan l on l.organisation_id = o.id where l.organisation_id is not null or o.closed_at is not null on conflict do nothing;
end $$;
create function door.put_plan(org text, its_name text, its_files integer, its_agent_work integer, its_requests integer, its_waits boolean, its_end timestamptz) returns void language sql security definer set search_path = '' as $$
  insert into public.plan (organisation_id, name, files, agent_work, requests, waits, ends_at) values (org, its_name, its_files, its_agent_work, its_requests, its_waits, its_end)
    on conflict (organisation_id) do update set name = its_name, files = its_files, agent_work = its_agent_work, requests = its_requests, waits = its_waits, ends_at = its_end, first_letter_at = null, last_letter_at = null $$;
create function door.begin_plan(its_name text, its_files integer, its_agent_work integer, its_requests integer, its_waits boolean, its_end timestamptz) returns void language sql security definer set search_path = '' as $$
  insert into public.plan (organisation_id, name, files, agent_work, requests, waits, ends_at) select o.id, its_name, its_files, its_agent_work, its_requests, its_waits, its_end from public.organisation o where o.id = (door.context())[1] and o.made_at = now() on conflict do nothing $$;
create function door.plan_and_use() returns table (plan text, most_files integer, most_agent_work integer, ends_at timestamptz, files integer, agent_work integer) language sql stable security definer set search_path = '' as $$
  select l.name, l.files, l.agent_work, l.ends_at, (select count(*)::integer from public.artifact a where a.organisation_id = o.id and not a.gone),
    coalesce((select w.used from public.agent_work w where w.organisation_id = o.id and w.day = (now() at time zone 'utc')::date), 0)
  from public.organisation o left join public.plan l on l.organisation_id = o.id where o.id = (door.context())[1] $$;
create or replace function door.delete_organisation() returns void language plpgsql security definer set search_path = '' as $$
declare org text := (door.context())[1]; people text[]; done oid[] := '{}'; next oid; begin
  if not exists (select from public.organisation o where o.id = org and o.closed_for = 'deleting') then raise exception 'not_allowed'; end if;
  select coalesce(array_agg(m.person_id), '{}') into people from public.member m where m.organisation_id = org and not exists (select from public.member o where o.person_id = m.person_id and o.organisation_id <> org);
  loop
    select c.oid into next from pg_catalog.pg_class c join pg_catalog.pg_attribute a on a.attrelid = c.oid and a.attname = 'organisation_id' and not a.attisdropped
      where c.relkind = 'r' and c.relnamespace = 'public'::regnamespace and c.oid <> all (done)
        and not exists (select from pg_catalog.pg_constraint k join pg_catalog.pg_attribute b on b.attrelid = k.conrelid and b.attname = 'organisation_id' where k.contype = 'f' and k.confrelid = c.oid and k.conrelid <> c.oid and k.conrelid <> all (done)) limit 1;
    exit when next is null;
    execute format('delete from %s where organisation_id = $1', next::regclass) using org;
    done := done || next;
  end loop;
  delete from public.organisation o where o.id = org;
  delete from public.person p where p.id = any (people); end $$;

alter function door.proof owner to office_gate;
alter function door.context owner to office_gate;
alter function door.principals owner to office_gate;
alter function door.own owner to office_gate;
alter function door.open owner to office_gate;
alter function door.enter owner to office_gate;
alter function door.behind_address owner to office_gate;
alter function door.shared_from owner to office_gate;
alter function door.holds_file owner to office_gate;
alter function door.asks_about owner to office_gate;
alter function door.hear owner to office_gate;
alter function door.closed owner to office_gate;
alter function door.bring_back owner to office_gate;
alter function door.next_job owner to office_gate;
alter function door.go_on owner to office_gate;
alter function door.put_plan owner to office_gate;
alter function door.begin_plan owner to office_gate;
alter function door.plan_and_use owner to office_gate;
revoke execute on all functions in schema door from public;
grant execute on function door.principals, door.own to office_app, office_work;
grant execute on function door.enter to office_app;
grant execute on function door.behind_address, door.shared_from, door.holds_file, door.asks_about, door.hear, door.closed, door.bring_back to office_door;
grant execute on function door.next_job, door.go_on to office_work;
grant execute on function door.put_plan to office_work, office_door;
grant execute on function door.begin_plan, door.plan_and_use to office_app;
