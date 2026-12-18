-- Organisations are kept apart in three ways. Every reference between rows includes the organisation. The database itself
-- hides rows of other organisations from the server's account. And the server never names a person or an organisation:
-- it hands over the key of a session, and the database looks up who that is, for which organisation and in which app.
create role app login password 'throwaway';
create role door nologin;
create table organisation (id text primary key, name text not null);
create table person (id text primary key);
create table identity (issuer text not null, subject text not null, person_id text not null references person, primary key (issuer, subject));
-- Someone who leaves keeps the row, because history names them. They cannot enter any more.
create table member (organisation_id text not null references organisation, person_id text not null references person, left_at timestamptz, primary key (organisation_id, person_id));
-- One person, in one organisation, in one app. Someone who works for two organisations has a session for each, and so has each agent they connect. Only a fingerprint of the key is kept.
create table session (
  organisation_id text not null, person_id text not null, app text not null, key_print text primary key, ends_at timestamptz not null, ended_at timestamptz,
  foreign key (organisation_id, person_id) references member (organisation_id, person_id));
create table workspace (organisation_id text not null references organisation, id text not null, revision bigint not null default 0, primary key (organisation_id, id));
create table folder (
  organisation_id text not null, workspace_id text not null, id text not null, parent_id text, name text not null check (name <> '' and length(name) <= 100 and name !~ '/'),
  moved_in bigint not null default 0, gone boolean not null default false,
  primary key (organisation_id, id), unique (organisation_id, workspace_id, id),
  foreign key (organisation_id, workspace_id) references workspace (organisation_id, id),
  foreign key (organisation_id, workspace_id, parent_id) references folder (organisation_id, workspace_id, id));
create function plain(name text) returns text language sql immutable as $$ select lower(normalize(name, NFC)) $$;
create unique index one_name on folder (organisation_id, workspace_id, coalesce(parent_id, ''), plain(name)) where not gone;
create table artifact (
  organisation_id text not null, workspace_id text not null, id text not null, folder_id text, title text not null, revision bigint not null default 0, restricted boolean not null default false, moved_in bigint not null default 0, gone boolean not null default false,
  primary key (organisation_id, id),
  foreign key (organisation_id, workspace_id) references workspace (organisation_id, id),
  foreign key (organisation_id, workspace_id, folder_id) references folder (organisation_id, workspace_id, id));
create index in_folder on artifact (organisation_id, workspace_id, folder_id);
create index folder_in on folder (organisation_id, workspace_id, parent_id);
create table access (
  organisation_id text not null, person_id text not null, workspace_id text, artifact_id text, role text not null check (role in ('viewer', 'commenter', 'editor', 'owner')),
  check (num_nonnulls(workspace_id, artifact_id) = 1),
  foreign key (organisation_id, person_id) references member (organisation_id, person_id),
  foreign key (organisation_id, workspace_id) references workspace (organisation_id, id),
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id));
create table folder_change (
  organisation_id text not null, workspace_id text not null, revision bigint not null, person_id text not null, before jsonb not null, after jsonb not null,
  primary key (organisation_id, workspace_id, revision),
  foreign key (organisation_id, person_id) references member (organisation_id, person_id),
  foreign key (organisation_id, workspace_id) references workspace (organisation_id, id));
-- Work that keeps the files right, such as refreshing links and search, belongs to nobody. So it goes on when the person whose edit caused it has left. Work that somebody asked for is done as that person, or not at all.
create table job (
  organisation_id text not null, id text not null, person_id text, what text not null, taken_until timestamptz, done boolean not null default false, dropped boolean not null default false, primary key (organisation_id, id),
  check ((person_id is null) = (what in ('refresh links', 'refresh search', 'empty the bin'))),
  foreign key (organisation_id, person_id) references member (organisation_id, person_id));

-- ---------------------------------------------------------------- the door
-- The few questions that come before an organisation is known. These functions are all there is. They belong to an account
-- that can read six small tables and no file, so even a mistake in one of them opens no file.
create schema door authorization door; grant usage on schema door to app;
create table door.secret (value text not null); insert into door.secret values (gen_random_uuid()::text || gen_random_uuid()::text);
alter table door.secret enable row level security; create policy own on door.secret for select to door using (true); grant select on door.secret to door;
grant select on identity, person, member, organisation, job, session to door; grant insert on identity, person, session to door; grant update (taken_until, done, dropped) on job to door;
set role door;
-- It holds for one transaction on one connection. Whoever keeps it and shows it again later gets nothing.
create function door.proof(org text, who text, app text) returns text language sql stable security definer set search_path = '' as $$
  select encode(sha256(convert_to(jsonb_build_array(value, org, who, app, pg_backend_pid(), transaction_timestamp())::text, 'UTF8')), 'hex') from door.secret $$;
revoke all on function door.proof from public;
create function door.open(org text, who text, app text) returns void language sql security definer set search_path = '' as $$
  select set_config('app.context', jsonb_build_array(org, who, app, door.proof(org, who, app))::text, true) $$;
revoke all on function door.open from public;
create function door.context() returns text[] language sql stable security definer set search_path = '' as $$
  select array[c ->> 0, nullif(c ->> 1, ''), c ->> 2] from (select nullif(current_setting('app.context', true), '')::jsonb as c) x where c ->> 3 = door.proof(c ->> 0, c ->> 1, c ->> 2) $$;
-- Once, at the start of each transaction. The key is all that the server has. It names nobody, so it cannot name the wrong one.
create function door.enter(key text) returns void language plpgsql security definer set search_path = '' as $$ declare s record; begin
  select x.* into s from public.session x join public.member m on m.organisation_id = x.organisation_id and m.person_id = x.person_id
    where x.key_print = encode(sha256(convert_to(key, 'UTF8')), 'hex') and x.ended_at is null and x.ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if; perform door.open(s.organisation_id, s.person_id, s.app); end $$;
-- Signing in. All of these take what our sign-in service has confirmed, and never a person of ours.
create function door.person_for(from_issuer text, its_subject text, new_id text) returns text language plpgsql security definer set search_path = '' as $$ declare found_one text; begin
  select person_id into found_one from public.identity where issuer = from_issuer and subject = its_subject; if found then return found_one; end if;
  insert into public.person values (new_id); insert into public.identity values (from_issuer, its_subject, new_id); return new_id; end $$;
create function door.organisations_of(from_issuer text, its_subject text) returns table (id text, name text) language sql stable security definer set search_path = '' as $$
  select o.id, o.name from public.identity i join public.member m using (person_id) join public.organisation o on o.id = m.organisation_id where i.issuer = from_issuer and i.subject = its_subject and m.left_at is null order by 2 $$;
-- The person chooses one of their organisations, or approves an agent for one. Working in another one takes another session.
create function door.start(from_issuer text, its_subject text, org text, for_app text) returns text language plpgsql security definer set search_path = '' as $$ declare who text; key text := gen_random_uuid()::text || gen_random_uuid()::text; begin
  select person_id into who from public.identity i join public.member m using (person_id) where i.issuer = from_issuer and i.subject = its_subject and m.organisation_id = org and m.left_at is null; if not found then raise exception 'not_a_member'; end if;
  insert into public.session values (org, who, for_app, encode(sha256(convert_to(key, 'UTF8')), 'hex'), now() + interval '30 days', null); return key; end $$;
-- A worker asks for work. It never says for whom: taking a job also enters its organisation, as the person who asked for it or as nobody.
create function door.next_job() returns text language plpgsql security definer set search_path = '' as $$ declare j record; begin loop
  select * into j from public.job x where not done and (taken_until is null or taken_until < now()) limit 1 for update skip locked; if not found then return null; end if;
  if j.person_id is null or exists (select from public.member m where m.organisation_id = j.organisation_id and m.person_id = j.person_id and m.left_at is null) then
    update public.job set taken_until = now() + interval '5 minutes' where organisation_id = j.organisation_id and id = j.id; perform door.open(j.organisation_id, coalesce(j.person_id, ''), 'worker'); return j.id; end if;
  update public.job set done = true, dropped = true where organisation_id = j.organisation_id and id = j.id; end loop; end $$;
reset role;
create function here() returns text language sql stable as $$ select (door.context())[1] $$;
-- Who is asking. No function below takes a person, so none can be given the wrong one. For the work that belongs to nobody it is empty, and then nothing that needs a role is open.
create function me() returns text language sql stable as $$ select (door.context())[2] $$;

do $$ declare t text; begin
  foreach t in array array['member', 'session', 'workspace', 'folder', 'artifact', 'access', 'folder_change'] loop
    execute format('alter table %I enable row level security', t);
    execute format('create policy own on %I to app using (organisation_id = (select here())) with check (organisation_id = (select here()))', t);
  end loop;
  foreach t in array array['organisation', 'person', 'identity', 'member', 'job', 'session'] loop execute format('alter table %I enable row level security; create policy door on %I to door using (true) with check (true)', t, t); end loop;
end $$;
-- Work is done later as the person it names. So somebody can ask for it only in their own name, or in nobody's.
alter table job enable row level security; create policy own on job to app using (organisation_id = (select here()) and (person_id is null or person_id = (select me()))) with check (organisation_id = (select here()) and (person_id is null or person_id = (select me())));
create policy own on organisation to app using (id = (select here())); create policy own on person to app using (exists (select from member m where m.person_id = person.id));
grant select (organisation_id, person_id, app, ends_at, ended_at), update (ended_at) on session to app;
grant select, insert, update, delete on member, workspace, folder, artifact, access, folder_change to app;
grant select, insert on job to app; grant update (done) on job to app;
grant select on organisation, person to app;

-- ---------------------------------------------------------------- folders
-- Stands in for the server's own code. Every function first takes the workspace's row, and only then looks at anything.
-- So nothing can change between looking and saving. They work out what each item should look like, and one function saves it.
create function can_see(a artifact) returns boolean language sql stable as $$
  select exists (select from access g where g.person_id = (select me()) and (g.artifact_id = a.id or (not a.restricted and g.workspace_id = a.workspace_id))) $$;
create function owns(a artifact) returns boolean language sql stable as $$
  select exists (select from access g where g.person_id = (select me()) and g.role = 'owner' and (g.artifact_id = a.id or (not a.restricted and g.workspace_id = a.workspace_id))) $$;
create function hold(w text) returns bigint language plpgsql as $$ declare r bigint; its_role text; begin
  -- Asked before waiting in the queue, so that a stranger cannot hold anyone up, and again after it, because the role may have gone while we waited.
  for turn in 1 .. 2 loop
    select role into its_role from access where workspace_id = w and person_id = me(); if not found then raise exception 'not_found'; end if;
    if its_role not in ('editor', 'owner') then raise exception 'not_allowed'; end if;
    if turn = 1 then select revision into r from workspace where id = w for update; end if; end loop; return r; end $$;
create type item as (kind text, id text, "in" text, name text, gone boolean);
create function items_now(w text, ids text[]) returns setof item language sql stable as $$
  select 'folder', id, parent_id, name, gone from folder where workspace_id = w and id = any (ids)
  union all select 'artifact', id, folder_id, title, gone from artifact where workspace_id = w and id = any (ids) $$;
create function put(w text, wanted item[], base bigint) returns bigint language plpgsql as $$
declare r bigint; was item[]; hidden item[]; names text; begin
  if coalesce(cardinality(wanted), 0) = 0 then raise exception 'not_found'; end if;
  if (select count(distinct id) < count(*) from unnest(wanted)) then raise exception 'twice'; end if;
  if exists (select from unnest(wanted) x left join artifact a on a.id = x.id left join folder f on f.id = x.id where coalesce(a.moved_in, f.moved_in) > base) then raise exception 'changed_since'; end if;
  -- A file that this person cannot see moves for one reason only: the folder it was in comes back. Nothing they ask for can name it.
  if exists (select from unnest(wanted) x join artifact a on a.id = x.id where not can_see(a) and not exists (select from unnest(wanted) g join folder f on f.id = g.id where g.id = x."in" and f.gone and not g.gone)) then raise exception 'not_found'; end if;
  -- The only way into the bin. It needs the file's owner, however the request was worded.
  select string_agg(a.id, ', ') into names from unnest(wanted) x join artifact a on a.id = x.id where x.gone and not a.gone and not owns(a); if names is not null then raise exception 'not_owner: %', names; end if;
  -- What this person cannot see moves up to the nearest folder that stays. Refusing would tell them that it is there.
  with recursive going as (select * from unnest(wanted) x where x.kind = 'folder' and x.gone), up as (
    select a.id, a.title, g."in" as "at" from artifact a join going g on g.id = a.folder_id where a.workspace_id = w and not a.gone and not can_see(a)
    union all select up.id, up.title, g."in" from up join going g on g.id = up."at")
  select array_agg(('artifact', up.id, up."at", up.title, false)::item) into hidden from up where up."at" is null or not exists (select from going g where g.id = up."at");
  wanted := wanted || coalesce(hidden, '{}');
  update workspace set revision = revision + 1 where id = w returning revision into r;
  select array_agg(n) into was from items_now(w, (select array_agg(id) from unnest(wanted))) n;
  update artifact a set folder_id = x."in", gone = x.gone, moved_in = r from unnest(wanted) x where x.kind = 'artifact' and a.id = x.id and a.workspace_id = w;
  update folder f set parent_id = x."in", name = x.name, gone = x.gone, moved_in = r from unnest(wanted) x where x.kind = 'folder' and f.id = x.id and f.workspace_id = w;
  insert into folder (organisation_id, workspace_id, id, parent_id, name, gone, moved_in) select here(), w, x.id, x."in", x.name, x.gone, r from unnest(wanted) x where x.kind = 'folder' and not exists (select from unnest(was) b where b.id = x.id);
  insert into artifact (organisation_id, workspace_id, id, folder_id, title, gone, moved_in) select here(), w, x.id, x."in", x.name, x.gone, r from unnest(wanted) x where x.kind = 'artifact' and not exists (select from unnest(was) b where b.id = x.id);
  -- Judged once, as a whole, after everything has its new place. If anything is wrong, the transaction leaves no trace.
  if exists (select from folder f join folder p on p.id = f.parent_id where f.workspace_id = w and not f.gone and p.gone) or exists (select from artifact a join folder p on p.id = a.folder_id where a.workspace_id = w and not a.gone and p.gone) then raise exception 'not_empty'; end if;
  if (with recursive down as (select id, 1 as depth from folder where workspace_id = w and parent_id is null and not gone union all select f.id, depth + 1 from folder f join down on f.parent_id = down.id where f.workspace_id = w and not f.gone)
    select max(depth) > 10 from down) then raise exception 'too_deep'; end if;
  if (with recursive down as (select id from folder where workspace_id = w and parent_id is null and not gone union select f.id from folder f join down on f.parent_id = down.id where f.workspace_id = w and not f.gone)
    select count(*) from down) <> (select count(*) from folder where workspace_id = w and not gone) then raise exception 'inside_itself'; end if;
  insert into folder_change values (here(), w, r, me(), coalesce((select jsonb_agg(to_jsonb(n)) from unnest(was) n), '[]'), (select jsonb_agg(to_jsonb(n)) from unnest(wanted) n)); return r;
end $$;
-- A new item must be new. Nothing that exists is ever newer than "never", so an ID that is taken is refused.
create function add_folder(w text, new_id text, called text, into_folder text) returns bigint language plpgsql as $$ begin perform hold(w); return put(w, array[('folder', new_id, into_folder, called, false)::item], -1); end $$;
create function add_file(w text, file text, into_folder text) returns bigint language plpgsql as $$ declare r bigint; begin perform hold(w); r := put(w, array[('artifact', file, into_folder, file, false)::item], -1);
  insert into access (organisation_id, person_id, artifact_id, role) values (here(), me(), file, 'owner'); return r; end $$;
create function rename_folder(w text, which text, called text, base bigint) returns bigint language plpgsql as $$ begin perform hold(w);
  return put(w, (select array_agg((n.kind, n.id, n."in", called, false)::item) from items_now(w, array[which]) n where kind = 'folder' and not gone), base); end $$;
create function move_items(w text, ids text[], into_folder text, base bigint) returns bigint language plpgsql as $$ declare found item[]; begin perform hold(w);
  if (select count(distinct i) < count(*) from unnest(ids) i) then raise exception 'twice'; end if;
  select array_agg((n.kind, n.id, into_folder, n.name, false)::item) into found from items_now(w, ids) n where not n.gone and (n.kind = 'folder' or exists (select from artifact a where a.id = n.id and can_see(a)));
  if coalesce(cardinality(found), 0) <> cardinality(ids) then raise exception 'not_found'; end if;
  return put(w, found, base); end $$;
create function remove_empty_folder(w text, which text, base bigint) returns bigint language plpgsql as $$ begin perform hold(w);
  if exists (select from folder where parent_id = which and not gone) or exists (select from artifact a where a.folder_id = which and not gone and can_see(a)) then raise exception 'not_empty'; end if;
  return put(w, (select array_agg((n.kind, n.id, n."in", n.name, true)::item) from items_now(w, array[which]) n where kind = 'folder' and not gone), base); end $$;
-- What the person is shown and approves: everything in the folder that they can see, each in the version that they see. So a file that was renamed, moved or edited after that is not the one they approved.
create function in_folder(w text, which text) returns text[] language sql stable as $$
  with recursive down as (select id from folder where workspace_id = w and id = which and not gone union select f.id from folder f join down on f.parent_id = down.id where not f.gone)
  select array_agg(x order by x) from (select f.id || '@' || f.moved_in from down join folder f on f.id = down.id union all select a.id || '@' || a.moved_in || '@' || a.revision from artifact a join down on a.folder_id = down.id where not a.gone and can_see(a)) y (x) $$;
-- The list is made again under the lock. If it is not the list that was approved, nothing is deleted.
create function bin_folder(w text, which text, approved text[]) returns bigint language plpgsql as $$ begin perform hold(w);
  if in_folder(w, which) is distinct from (select array_agg(i order by i) from unnest(approved) i) then raise exception 'changed_since'; end if;
  return put(w, (select array_agg((n.kind, n.id, n."in", n.name, true)::item) from items_now(w, (select array_agg(split_part(i, '@', 1)) from unnest(approved) i)) n), 9e15::bigint); end $$;
-- What a change did, as far as this person can see it. A file that they cannot see is left where it is, with one exception:
-- if the change deleted the folder it was in, it goes back with the folder, unless its own people have moved it since.
create function to_put_back(w text, which bigint) returns setof item language sql stable as $$
  with was as (select b.* from folder_change c, jsonb_populate_recordset(null::item, c.before) b where c.workspace_id = w and c.revision = which), became as (select x.* from folder_change c, jsonb_populate_recordset(null::item, c.after) x where c.workspace_id = w and c.revision = which)
  select x.kind, x.id, b."in", coalesce(b.name, x.name), coalesce(b.gone, true) from became x left join was b on b.id = x.id left join artifact a on a.id = x.id
  where x.kind = 'folder' or can_see(a) or a.moved_in = which and exists (select from became g join was h on h.id = g.id where g.kind = 'folder' and g.gone and not h.gone and g.id = b."in") $$;
create function undo_change(w text, which bigint) returns bigint language plpgsql as $$ begin perform hold(w);
  return put(w, (select array_agg(x) from to_put_back(w, which) x), which); end $$;
-- A folder that comes back finds a free place and a free name. What was in it comes back with it, except what has been moved since.
create function restore_folder(w text, which bigint, top text) returns bigint language plpgsql as $$ declare back item[]; home text; called text; n int := 1; begin perform hold(w);
  select array_agg(x) into back from to_put_back(w, which) x left join artifact a on a.id = x.id where x.kind = 'folder' or a.moved_in = which;
  select x."in", x.name into home, called from unnest(back) x where x.id = top and x.kind = 'folder'; if not found then raise exception 'not_found'; end if;
  if exists (select from folder where id = home and gone) then home := null; end if;
  while exists (select from folder where workspace_id = w and parent_id is not distinct from home and not gone and plain(name) = plain(case n when 1 then called else called || ' (' || n || ')' end)) loop n := n + 1; end loop;
  if n > 1 then called := called || ' (' || n || ')'; end if;
  return put(w, (select array_agg((x.kind, x.id, case when x.id = top then home else x."in" end, case when x.id = top then called else x.name end, false)::item) from unnest(back) x), which); end $$;
-- What one person may read of the history. A file that is gone for good is shown to nobody, because nobody can say any more who could see it.
create function history_for(w text) returns table (revision bigint, id text) language sql stable as $$
  select c.revision, x.id from folder_change c, jsonb_populate_recordset(null::item, c.after) x left join artifact a on a.id = x.id where c.workspace_id = w and (x.kind = 'folder' or can_see(a)) $$;
