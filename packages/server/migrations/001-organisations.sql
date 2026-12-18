create extension if not exists pg_trgm;

create table installation (one boolean primary key default true check (one), generation text not null);
insert into installation (generation) values ('g1');

create table organisation (id text primary key, name text not null check (name <> ''), made_at timestamptz not null default now());
create table person (id text primary key, name text not null, email text not null, colour text not null);
create table identity (issuer text not null, subject text not null, person_id text not null references person, email text not null, added_at timestamptz not null default now(), primary key (issuer, subject));
create table password (email text primary key check (email = lower(email)), subject text not null unique, salt text not null, hash text not null);
create table member (
  organisation_id text not null references organisation, person_id text not null references person,
  administrator boolean not null default false, joined_at timestamptz not null default now(), left_at timestamptz,
  primary key (organisation_id, person_id));

create table client (id text primary key, name text not null, redirects text[] not null, made_at timestamptz not null default now());
create table arrival (
  id text primary key, key_print text not null unique, person_id text not null references person, email text not null, email_checked boolean not null,
  app text not null, app_name text not null, kind text not null check (kind in ('web', 'agent', 'application')), only_reads boolean not null, resource text not null default '',
  organisation_id text, days integer not null default 30, ends_at timestamptz not null default now() + interval '10 minutes', used_at timestamptz,
  foreign key (organisation_id, person_id) references member (organisation_id, person_id));
create table code (
  print text primary key, arrival_id text not null references arrival, client_id text not null references client, redirect text not null, challenge text not null,
  ends_at timestamptz not null default now() + interval '2 minutes', used_at timestamptz, session_id text);
create table session (
  organisation_id text not null, id text not null, person_id text not null, app text not null, app_name text not null, kind text not null check (kind in ('web', 'agent', 'application')),
  only_reads boolean not null, resource text not null default '', client_id text, key_print text not null unique, key_ends_at timestamptz not null,
  refresh_print text unique, old_refresh_print text unique, started_at timestamptz not null default now(), ends_at timestamptz not null, ended_at timestamptz,
  primary key (organisation_id, id),
  foreign key (organisation_id, person_id) references member (organisation_id, person_id));
create index session_of on session (organisation_id, person_id);
create table invite (
  organisation_id text not null references organisation, id text not null, key_print text not null unique, email text not null check (email = lower(email)), administrator boolean not null default false,
  invited_by text not null, made_at timestamptz not null default now(), ends_at timestamptz not null default now() + interval '7 days', used_by text, used_issuer text, used_at timestamptz,
  primary key (organisation_id, id),
  foreign key (organisation_id, invited_by) references member (organisation_id, person_id));
create table first_use (key_print text primary key, made_at timestamptz not null default now(), used_at timestamptz);

create table job (
  organisation_id text not null references organisation, id text not null, session_id text, what text not null, about text not null default '', asked jsonb not null default '{}',
  due_at timestamptz not null default now(), taken_until timestamptz, claim text, tries integer not null default 0, done_at timestamptz, dropped boolean not null default false, answer jsonb,
  primary key (organisation_id, id),
  check ((session_id is null) = (what in ('refresh links', 'refresh search', 'empty the bin', 'save a snapshot', 'close old drafts'))),
  foreign key (organisation_id, session_id) references session (organisation_id, id));
create index job_due on job (due_at) where done_at is null;
create unique index job_once on job (organisation_id, what, about) where done_at is null and taken_until is null and session_id is null;

create schema door;
grant usage on schema door to office_app, office_work, office_door, office_gate;
create table door.secret (value text not null);
insert into door.secret values (gen_random_uuid()::text || gen_random_uuid()::text);
alter table door.secret enable row level security;
create policy own on door.secret for select to office_gate using (true);
grant select on door.secret to office_gate;
do $$ declare t text; begin
  foreach t in array array['installation', 'organisation', 'person', 'identity', 'password', 'member', 'client', 'arrival', 'code', 'session', 'invite', 'first_use', 'job'] loop
    execute format('alter table %I enable row level security', t);
    execute format('create policy door on %I to office_gate using (true) with check (true)', t);
  end loop;
end $$;
grant usage on schema public to office_gate, office_rows, office_app, office_work, office_door;
grant select on installation, organisation, person, identity, password, member, client, arrival, code, session, invite, first_use, job to office_gate;
grant insert on organisation, person, identity, password, member, client, arrival, code, session, first_use to office_gate;
grant update on person, password, member, arrival, code, session, invite, first_use to office_gate;
grant update (taken_until, claim, tries, done_at, dropped) on job to office_gate;
grant delete on password, identity, arrival, code, first_use to office_gate;

grant create on schema door to office_gate;
set role office_gate;
create function door.print(key text) returns text language sql immutable set search_path = '' as $$ select encode(sha256(convert_to(key, 'UTF8')), 'hex') $$;
create function door.fresh_key(prefix text) returns text language sql volatile set search_path = '' as $$ select prefix || replace(gen_random_uuid()::text || gen_random_uuid()::text, '-', '') $$;
create function door.fresh_id(prefix text) returns text language sql volatile set search_path = '' as $$ select prefix || replace(gen_random_uuid()::text, '-', '') $$;
create function door.proof(org text, who text, session text) returns text language sql stable security definer set search_path = '' as $$
  select encode(sha256(convert_to(jsonb_build_array(value, org, who, session, pg_backend_pid(), transaction_timestamp())::text, 'UTF8')), 'hex') from door.secret $$;
create function door.open(org text, who text, session text) returns void language sql security definer set search_path = '' as $$
  select set_config('office.context', jsonb_build_array(org, who, session, door.proof(org, who, session))::text, true) $$;
create function door.context() returns text[] language sql stable security definer set search_path = '' as $$
  select array[c ->> 0, nullif(c ->> 1, ''), nullif(c ->> 2, '')] from (select nullif(current_setting('office.context', true), '')::jsonb as c) x where c ->> 3 = door.proof(c ->> 0, c ->> 1, c ->> 2) $$;

create type door.entered as (organisation_id text, organisation text, person_id text, person text, colour text, session_id text, app text, app_name text, kind text, only_reads boolean, resource text, administrator boolean, generation text, ends_at timestamptz);
create function door.enter(key text) returns door.entered language plpgsql security definer set search_path = '' as $$ declare found_one door.entered; begin
  select s.organisation_id, o.name, s.person_id, p.name, p.colour, s.id, s.app, s.app_name, s.kind, s.only_reads, s.resource, m.administrator, (select generation from public.installation), s.ends_at into found_one
    from public.session s join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id join public.organisation o on o.id = s.organisation_id join public.person p on p.id = s.person_id
    where s.key_print = door.print(key) and s.ended_at is null and s.ends_at > now() and s.key_ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if;
  perform door.open(found_one.organisation_id, found_one.person_id, found_one.session_id); return found_one; end $$;

create function door.password_of(for_email text) returns table (subject text, salt text, hash text) language sql stable security definer set search_path = '' as $$
  select p.subject, p.salt, p.hash from public.password p where p.email = lower(for_email) $$;
create function door.arrive(from_issuer text, its_subject text, its_email text, checked boolean, its_name text, for_app text, for_app_name text) returns text language plpgsql security definer set search_path = '' as $$
declare who text; key text := door.fresh_key('ar_'); begin
  select person_id into who from public.identity where issuer = from_issuer and subject = its_subject;
  if not found then
    who := door.fresh_id('u_');
    insert into public.person values (who, its_name, its_email, '#' || substr(md5(who), 1, 6));
    insert into public.identity (issuer, subject, person_id, email) values (from_issuer, its_subject, who, its_email);
  end if;
  insert into public.arrival (id, key_print, person_id, email, email_checked, app, app_name, kind, only_reads) values (door.fresh_id('r_'), door.print(key), who, lower(its_email), checked, for_app, for_app_name, 'web', false);
  return key; end $$;
create function door.organisations_of(arrival_key text) returns table (id text, name text) language sql stable security definer set search_path = '' as $$
  select o.id, o.name from public.arrival a join public.member m on m.person_id = a.person_id and m.left_at is null join public.organisation o on o.id = m.organisation_id
  where a.key_print = door.print(arrival_key) and a.used_at is null and a.ends_at > now() order by o.name $$;
create function door.choose(arrival_key text, org text) returns void language plpgsql security definer set search_path = '' as $$ begin
  update public.arrival a set organisation_id = org where a.key_print = door.print(arrival_key) and a.used_at is null and a.ends_at > now() and a.organisation_id is null
    and exists (select from public.member m where m.organisation_id = org and m.person_id = a.person_id and m.left_at is null);
  if not found then raise exception 'not_a_member'; end if; end $$;
create function door.arrived(arrival_key text) returns table (person text, email text, organisation text, app text, app_name text, kind text, only_reads boolean, print text) language sql stable security definer set search_path = '' as $$
  select p.name, a.email, o.name, a.app, a.app_name, a.kind, a.only_reads, door.print(jsonb_build_array(a.id, a.person_id, a.organisation_id, a.app, a.app_name, a.kind, a.only_reads, a.resource)::text)
  from public.arrival a join public.person p on p.id = a.person_id left join public.organisation o on o.id = a.organisation_id
  where a.key_print = door.print(arrival_key) and a.used_at is null and a.ends_at > now() $$;
create function door.begin_session(which text, for_client text) returns table (session_id text, key text, refresh text, key_ends_at timestamptz) language plpgsql security definer set search_path = '' as $$
declare a record; new_key text; new_refresh text; its_end timestamptz; its_id text := door.fresh_id('s_'); begin
  update public.arrival x set used_at = now() where x.id = which and x.used_at is null and x.organisation_id is not null
    and exists (select from public.member m where m.organisation_id = x.organisation_id and m.person_id = x.person_id and m.left_at is null) returning * into a;
  if not found then raise exception 'no_session'; end if;
  new_key := door.fresh_key(case a.kind when 'web' then 'ow_' else 'ok_' end); its_end := now() + make_interval(days => a.days);
  if for_client is not null then new_refresh := door.fresh_key('or_'); end if;
  insert into public.session (organisation_id, id, person_id, app, app_name, kind, only_reads, resource, client_id, key_print, key_ends_at, refresh_print, ends_at)
    values (a.organisation_id, its_id, a.person_id, a.app, a.app_name, a.kind, a.only_reads, a.resource, for_client, door.print(new_key), case when for_client is null then its_end else now() + interval '1 hour' end, door.print(new_refresh), its_end);
  return query select its_id, new_key, new_refresh, case when for_client is null then its_end else now() + interval '1 hour' end; end $$;
create function door.start(arrival_key text, confirmed text) returns table (session_id text, key text, ends_at timestamptz) language plpgsql security definer set search_path = '' as $$ declare which text; begin
  if (select x.print from door.arrived(arrival_key) x) is distinct from confirmed then raise exception 'changed_since'; end if;
  select a.id into which from public.arrival a where a.key_print = door.print(arrival_key) and a.ends_at > now() for update;
  return query select b.session_id, b.key, b.key_ends_at from door.begin_session(which, null) b; end $$;

create function door.ask_for(web_key text, for_app text, for_app_name text, for_kind text, reads_only boolean, for_resource text, for_days integer) returns text language plpgsql security definer set search_path = '' as $$
declare s record; key text := door.fresh_key('ar_'); begin
  select x.*, p.email into s from public.session x join public.member m on m.organisation_id = x.organisation_id and m.person_id = x.person_id join public.person p on p.id = x.person_id
    where x.key_print = door.print(web_key) and x.kind = 'web' and x.ended_at is null and x.ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if;
  if for_kind = 'web' then raise exception 'not_allowed'; end if;
  insert into public.arrival (id, key_print, person_id, email, email_checked, app, app_name, kind, only_reads, resource, organisation_id, days)
    values (door.fresh_id('r_'), door.print(key), s.person_id, s.email, false, for_app, for_app_name, for_kind, reads_only, for_resource, s.organisation_id, least(for_days, 365));
  return key; end $$;

create function door.found_organisation(arrival_key text, called text) returns text language plpgsql security definer set search_path = '' as $$ declare who text; org text := door.fresh_id('o_'); begin
  select a.person_id into who from public.arrival a where a.key_print = door.print(arrival_key) and a.used_at is null and a.ends_at > now() and a.organisation_id is null for update;
  if not found then raise exception 'no_session'; end if;
  insert into public.organisation (id, name) values (org, called); insert into public.member (organisation_id, person_id, administrator) values (org, who, true); return org; end $$;
create function door.invitation(invite_key text) returns table (organisation text, email text) language sql stable security definer set search_path = '' as $$
  select o.name, i.email from public.invite i join public.organisation o on o.id = i.organisation_id where i.key_print = door.print(invite_key) and i.used_at is null and i.ends_at > now() $$;
create function door.accept_invite(arrival_key text, invite_key text) returns text language plpgsql security definer set search_path = '' as $$ declare a record; i record; begin
  select * into a from public.arrival x where x.key_print = door.print(arrival_key) and x.used_at is null and x.ends_at > now();
  if not found then raise exception 'no_session'; end if;
  select * into i from public.invite x where x.key_print = door.print(invite_key) and x.used_at is null and x.ends_at > now() for update;
  if not found or not a.email_checked or i.email <> a.email then raise exception 'not_found'; end if;
  insert into public.member (organisation_id, person_id, administrator) values (i.organisation_id, a.person_id, i.administrator)
    on conflict (organisation_id, person_id) do update set left_at = null, joined_at = now(), administrator = excluded.administrator;
  update public.invite set used_by = a.person_id, used_at = now(), used_issuer = (select string_agg(distinct d.issuer, ', ') from public.identity d where d.person_id = a.person_id) where organisation_id = i.organisation_id and id = i.id;
  return i.organisation_id; end $$;
create function door.set_password(invite_or_first_key text, its_email text, its_subject text, its_salt text, its_hash text) returns void language plpgsql security definer set search_path = '' as $$ begin
  if not exists (select from public.invite i where i.key_print = door.print(invite_or_first_key) and i.used_at is null and i.ends_at > now() and i.email = lower(its_email)) then
    update public.first_use f set used_at = now() where f.key_print = door.print(invite_or_first_key) and f.used_at is null; if not found then raise exception 'not_found'; end if;
  end if;
  if exists (select from public.password p join public.identity i on i.issuer = 'local' and i.subject = p.subject join public.member m on m.person_id = i.person_id and m.left_at is null where p.email = lower(its_email)) then raise exception 'taken'; end if;
  delete from public.password p where p.email = lower(its_email);
  insert into public.password values (lower(its_email), its_subject, its_salt, its_hash); end $$;
create function door.first_key() returns text language plpgsql security definer set search_path = '' as $$ declare key text := door.fresh_key('first_'); begin
  if exists (select from public.organisation) then return null; end if;
  delete from public.first_use where used_at is null; insert into public.first_use (key_print) values (door.print(key)); return key; end $$;

create function door.register_client(called text, its_redirects text[]) returns text language plpgsql security definer set search_path = '' as $$ declare new_id text := door.fresh_id('c_'); begin
  insert into public.client (id, name, redirects) values (new_id, called, its_redirects); return new_id; end $$;
create function door.client_of(which text) returns table (name text, redirects text[]) language sql stable security definer set search_path = '' as $$ select c.name, c.redirects from public.client c where c.id = which $$;
create function door.make_code(arrival_key text, confirmed text, for_client text, its_redirect text, its_challenge text) returns text language plpgsql security definer set search_path = '' as $$ declare which text; key text := door.fresh_key('oc_'); begin
  if (select x.print from door.arrived(arrival_key) x) is distinct from confirmed then raise exception 'changed_since'; end if;
  select a.id into which from public.arrival a where a.key_print = door.print(arrival_key) and a.app = for_client;
  if not found or not exists (select from public.client c where c.id = for_client and its_redirect = any (c.redirects)) then raise exception 'not_allowed'; end if;
  insert into public.code (print, arrival_id, client_id, redirect, challenge) values (door.print(key), which, for_client, its_redirect, its_challenge); return key; end $$;
create function door.use_code(key text, for_client text, its_redirect text, its_verifier text) returns table (key_out text, refresh text, key_ends_at timestamptz) language plpgsql security definer set search_path = '' as $$
declare c record; b record; begin
  select * into c from public.code x where x.print = door.print(key) for update;
  if not found or c.client_id <> for_client or c.redirect <> its_redirect or c.ends_at < now() then return; end if;
  if c.used_at is not null then update public.session s set ended_at = now() where s.id = c.session_id and s.ended_at is null; return; end if;
  if c.challenge <> translate(encode(sha256(convert_to(its_verifier, 'UTF8')), 'base64'), '+/=', '-_') then return; end if;
  select * into b from door.begin_session(c.arrival_id, for_client);
  update public.code x set used_at = now(), session_id = b.session_id where x.print = c.print;
  return query select b.key, b.refresh, b.key_ends_at; end $$;
create function door.refresh(old_key text, for_client text) returns table (key_out text, refresh text, key_ends_at timestamptz) language plpgsql security definer set search_path = '' as $$
declare new_key text := door.fresh_key('ok_'); new_refresh text := door.fresh_key('or_'); begin
  update public.session s set ended_at = now() where s.old_refresh_print = door.print(old_key) and s.ended_at is null; if found then return; end if;
  return query update public.session s set key_print = door.print(new_key), refresh_print = door.print(new_refresh), old_refresh_print = s.refresh_print, key_ends_at = least(now() + interval '1 hour', s.ends_at)
    where s.refresh_print = door.print(old_key) and s.client_id = for_client and s.ended_at is null and s.ends_at > now()
      and exists (select from public.member m where m.organisation_id = s.organisation_id and m.person_id = s.person_id and m.left_at is null)
    returning new_key, new_refresh, s.key_ends_at; end $$;
create function door.end_refresh(its_key text) returns void language sql security definer set search_path = '' as $$
  update public.session s set ended_at = now() where (s.refresh_print = door.print(its_key) or s.key_print = door.print(its_key)) and s.client_id is not null and s.ended_at is null $$;

create function door.next_job(kinds text[]) returns table (id text, what text, about text, asked jsonb, claim text, organisation_id text, session_id text) language plpgsql security definer set search_path = '' as $$ declare j record; its_claim text := door.fresh_id('k_'); begin loop
  select * into j from public.job x where x.done_at is null and x.due_at <= now() and (x.taken_until is null or x.taken_until < now()) and x.what = any (kinds) order by x.due_at limit 1 for update skip locked;
  if not found then return; end if;
  if j.tries < 5 and (j.session_id is null or door.holds(j.organisation_id, j.session_id) is not null) then
    update public.job x set taken_until = now() + interval '5 minutes', claim = its_claim, tries = x.tries + 1 where x.organisation_id = j.organisation_id and x.id = j.id;
    perform door.open(j.organisation_id, coalesce(door.holds(j.organisation_id, j.session_id), ''), coalesce(j.session_id, ''));
    return query select j.id, j.what, j.about, j.asked, its_claim, j.organisation_id, j.session_id; return;
  end if;
  update public.job x set done_at = now(), dropped = true where x.organisation_id = j.organisation_id and x.id = j.id; end loop; end $$;
create function door.holds(org text, which text) returns text language sql stable security definer set search_path = '' as $$
  select s.person_id from public.session s join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id
  where s.organisation_id = org and s.id = which and s.ended_at is null and s.ends_at > now() and m.left_at is null $$;
create function door.go_on(org text, which text, its_claim text) returns void language plpgsql security definer set search_path = '' as $$ declare j record; begin
  select * into j from public.job x where x.organisation_id = org and x.id = which and x.claim = its_claim and x.done_at is null and x.taken_until > now();
  if not found or (j.session_id is not null and door.holds(org, j.session_id) is null) then raise exception 'no_session'; end if;
  perform door.open(org, coalesce(door.holds(org, j.session_id), ''), coalesce(j.session_id, '')); end $$;
create function door.finish_job(org text, which text, its_claim text) returns void language sql security definer set search_path = '' as $$
  update public.job set done_at = now() where organisation_id = org and id = which and claim = its_claim $$;
create function door.organisations_with_work() returns table (id text) language sql stable security definer set search_path = '' as $$ select o.id from public.organisation o $$;
reset role;

revoke all on all functions in schema door from public;
grant execute on function door.context(), door.enter(text) to office_app, office_work;
grant execute on function door.next_job(text[]), door.go_on(text, text, text), door.finish_job(text, text, text) to office_work;
grant execute on function door.enter(text), door.password_of(text), door.arrive(text, text, text, boolean, text, text, text), door.organisations_of(text), door.choose(text, text), door.arrived(text), door.start(text, text),
  door.ask_for(text, text, text, text, boolean, text, integer), door.found_organisation(text, text), door.invitation(text), door.accept_invite(text, text), door.set_password(text, text, text, text, text), door.first_key(),
  door.register_client(text, text[]), door.client_of(text), door.make_code(text, text, text, text, text), door.use_code(text, text, text, text), door.refresh(text, text), door.end_refresh(text) to office_door;
drop function door.organisations_with_work();

create function here() returns text language sql stable as $$ select (door.context())[1] $$;
create function me() returns text language sql stable as $$ select (door.context())[2] $$;
create function my_session() returns text language sql stable as $$ select (door.context())[3] $$;
revoke all on function here(), me(), my_session() from public;
grant execute on function here(), me(), my_session() to office_rows;

create policy own on installation for select to office_rows using (true);
create policy own on organisation to office_rows using (id = (select here())) with check (id = (select here()));
create policy own on person for select to office_rows using (exists (select from member m where m.person_id = person.id));
create policy own on identity for select to office_rows using (person_id = (select me()));
create policy own on member to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()));
create policy own on session to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()));
create policy own on invite to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()) and invited_by = (select me()));
create policy own on job to office_rows using (organisation_id = (select here()) and (session_id is null or session_id = (select my_session()))) with check (organisation_id = (select here()) and (session_id is null or session_id = (select my_session())));
grant select on installation, organisation, person, member to office_rows;
grant select (issuer, person_id, email, added_at) on identity to office_rows;
grant update (name) on organisation to office_rows;
grant update (administrator, left_at) on member to office_rows;
grant select (organisation_id, id, person_id, app, app_name, kind, only_reads, started_at, ends_at, ended_at), update (ended_at) on session to office_rows;
alter table invite alter column organisation_id set default here();
alter table invite alter column invited_by set default me();
grant select (organisation_id, id, email, administrator, invited_by, made_at, ends_at, used_by, used_issuer, used_at), insert, delete on invite to office_rows;
alter table job alter column organisation_id set default here();
grant select, insert, delete on job to office_rows;
grant update (done_at, due_at, answer) on job to office_rows;
