create table team (organisation_id text not null default here() references organisation, id text not null, name text not null check (name <> ''), primary key (organisation_id, id));
create table team_member (
  organisation_id text not null default here(), team_id text not null, person_id text not null, primary key (organisation_id, team_id, person_id),
  foreign key (organisation_id, team_id) references team (organisation_id, id) on delete cascade,
  foreign key (organisation_id, person_id) references member (organisation_id, person_id));
create index team_of on team_member (organisation_id, person_id);
create table workspace (
  organisation_id text not null default here() references organisation, id text not null, name text not null check (name <> '' and length(name) <= 100 and name !~ '/'), personal_to text, zone text not null default 'UTC', revision bigint not null default 0,
  primary key (organisation_id, id), foreign key (organisation_id, personal_to) references member (organisation_id, person_id));
create unique index one_personal on workspace (organisation_id, personal_to) where personal_to is not null;
create table folder (
  organisation_id text not null default here(), workspace_id text not null, id text not null, parent_id text, name text not null check (name <> '' and length(name) <= 100 and name !~ '/'),
  moved_in bigint not null default 0, gone boolean not null default false, gone_at timestamptz,
  primary key (organisation_id, id), unique (organisation_id, workspace_id, id),
  foreign key (organisation_id, workspace_id) references workspace (organisation_id, id),
  foreign key (organisation_id, workspace_id, parent_id) references folder (organisation_id, workspace_id, id));
create function plain(name text) returns text language sql immutable as $$ select lower(normalize(name, NFC)) $$;
create unique index one_name on folder (organisation_id, workspace_id, coalesce(parent_id, ''), plain(name)) where not gone;
create index folder_in on folder (organisation_id, workspace_id, parent_id);
create table artifact (
  organisation_id text not null default here(), workspace_id text not null, id text not null, type text not null, folder_id text, title text not null check (title <> '' and length(title) <= 255),
  revision bigint not null default 0, restricted boolean not null default false, moved_in bigint not null default 0, gone boolean not null default false, gone_at timestamptz,
  made_by text, made_at timestamptz not null default now(), made_in text, first_from text, changed_at timestamptz not null default now(), searched_to bigint not null default 0,
  server text, server_number bigint not null default 0, server_until timestamptz, settled_on date, original text,
  primary key (organisation_id, id), unique (organisation_id, workspace_id, id),
  foreign key (organisation_id, workspace_id) references workspace (organisation_id, id),
  foreign key (organisation_id, made_by) references member (organisation_id, person_id),
  foreign key (organisation_id, workspace_id, folder_id) references folder (organisation_id, workspace_id, id));
create index in_folder on artifact (organisation_id, workspace_id, folder_id);
create index made_in on artifact (organisation_id, made_in) where made_in is not null;
create index gone_since on artifact (organisation_id, gone_at) where gone;
create table "grant" (
  organisation_id text not null default here(), id text not null, workspace_id text, artifact_id text, person_id text, team_id text, everyone boolean not null default false,
  role integer not null check (role between 1 and 4), made boolean not null default false, given_at timestamptz not null default now(),
  primary key (organisation_id, id),
  check (num_nonnulls(workspace_id, artifact_id) = 1), check (num_nonnulls(person_id, team_id) + everyone::int = 1),
  foreign key (organisation_id, person_id) references member (organisation_id, person_id),
  foreign key (organisation_id, team_id) references team (organisation_id, id) on delete cascade,
  foreign key (organisation_id, workspace_id) references workspace (organisation_id, id),
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id) on delete cascade);
create unique index one_grant on "grant" (organisation_id, coalesce(workspace_id, artifact_id), coalesce(person_id, team_id, 'everyone'));
create index grant_to on "grant" (organisation_id, person_id);
create index grant_on_file on "grant" (organisation_id, artifact_id) where artifact_id is not null;
create table access_change (
  organisation_id text not null default here(), number bigint generated always as identity, id text not null, about text not null, person_id text not null default me(), session_id text not null default my_session(), approval_id text, what jsonb not null, at timestamptz not null default now(),
  primary key (organisation_id, number),
  foreign key (organisation_id, person_id) references member (organisation_id, person_id),
  foreign key (organisation_id, session_id) references session (organisation_id, id));
create index access_about on access_change (organisation_id, about);
create table folder_change (
  organisation_id text not null default here(), workspace_id text not null, revision bigint not null, id text not null, person_id text not null default me(), request_id text, undoes text, says text not null default '', at timestamptz not null default now(), before jsonb not null, after jsonb not null,
  primary key (organisation_id, workspace_id, revision), unique (organisation_id, id),
  foreign key (organisation_id, person_id) references member (organisation_id, person_id),
  foreign key (organisation_id, workspace_id) references workspace (organisation_id, id));
create index folder_change_of on folder_change (organisation_id, request_id);

do $$ declare t text; begin
  foreach t in array array['team', 'team_member', 'workspace', 'folder', 'artifact', 'grant', 'access_change', 'folder_change'] loop
    execute format('alter table %I enable row level security', t);
    execute format('create policy own on %I to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()))', t);
  end loop;
end $$;
grant select, insert, update, delete on team, team_member, folder, artifact, "grant" to office_rows;
grant select, insert, update on workspace to office_rows;
grant select, insert on access_change, folder_change to office_rows;

create function my_grants() returns table (workspace_id text, artifact_id text, role integer) language sql stable as $$
  select g.workspace_id, g.artifact_id, g.role from "grant" g where g.person_id = (select me()) or (g.everyone and (select me()) is not null) or g.team_id in (select t.team_id from team_member t where t.person_id = (select me())) $$;
create function visible() returns table (artifact_id text, role integer) language sql stable as $$
  select x.id, max(x.role) from (
    select a.id, g.role from artifact a join my_grants() g on g.artifact_id = a.id
    union all select a.id, g.role from artifact a join my_grants() g on g.workspace_id = a.workspace_id where not a.restricted) x group by x.id $$;
create function role_on(which text) returns integer language sql stable as $$ select v.role from visible() v where v.artifact_id = which $$;
create function role_in(w text) returns integer language sql stable as $$ select max(g.role) from my_grants() g where g.workspace_id = w $$;
create function readers(which text) returns table (person_id text, role integer) language sql stable as $$
  select x.person_id, max(x.role) from (
    select coalesce(g.person_id, t.person_id, m.person_id) as person_id, g.role from artifact a
      join "grant" g on g.artifact_id = a.id or (g.workspace_id = a.workspace_id and not a.restricted)
      left join team_member t on t.team_id = g.team_id left join member m on g.everyone
    where a.id = which) x join member p on p.person_id = x.person_id and p.left_at is null group by x.person_id $$;

create function hold(w text) returns bigint language plpgsql as $$ declare r bigint; its_role integer; begin
  for turn in 1 .. 2 loop
    its_role := role_in(w); if its_role is null then raise exception 'not_found'; end if;
    if its_role < 3 then raise exception 'not_allowed'; end if;
    if turn = 1 then select revision into r from workspace where id = w for update; end if; end loop; return r; end $$;
create type item as (kind text, id text, "in" text, name text, gone boolean);
create function items_now(w text, ids text[]) returns setof item language sql stable as $$
  select 'folder', id, parent_id, name, gone from folder where workspace_id = w and id = any (ids)
  union all select 'artifact', id, folder_id, title, gone from artifact where workspace_id = w and id = any (ids) $$;
create function put(w text, wanted item[], base bigint, change text, request text, undone text, why text) returns bigint language plpgsql as $$
declare r bigint; was item[]; hidden item[]; names text; begin
  if coalesce(cardinality(wanted), 0) = 0 then raise exception 'not_found'; end if;
  if (select count(distinct id) < count(*) from unnest(wanted)) then raise exception 'twice'; end if;
  if exists (select from unnest(wanted) x join artifact a on a.id = x.id where role_on(a.id) is null and not exists (select from unnest(wanted) g join folder f on f.id = g.id where g.id = x."in" and f.gone and not g.gone)) then raise exception 'not_found'; end if;
  if exists (select from unnest(wanted) x left join artifact a on a.id = x.id left join folder f on f.id = x.id where coalesce(a.moved_in, f.moved_in) > base) then raise exception 'changed_since'; end if;
  select string_agg(a.id, ', ') into names from unnest(wanted) x join artifact a on a.id = x.id where x.gone and not a.gone and role_on(a.id) < 4; if names is not null then raise exception 'not_owner:%', names; end if;
  if exists (select from unnest(wanted) x left join folder f on f.id = x."in" and f.workspace_id = w where x."in" is not null and f.id is null and not exists (select from unnest(wanted) g where g.id = x."in" and g.kind = 'folder')) then raise exception 'not_found'; end if;
  with recursive going as (select * from unnest(wanted) x where x.kind = 'folder' and x.gone), up as (
    select a.id, a.title, g."in" as "at" from artifact a join going g on g.id = a.folder_id where a.workspace_id = w and not a.gone and role_on(a.id) is null
    union all select up.id, up.title, g."in" from up join going g on g.id = up."at")
  select array_agg(('artifact', up.id, up."at", up.title, false)::item) into hidden from up where up."at" is null or not exists (select from going g where g.id = up."at");
  wanted := wanted || coalesce(hidden, '{}');
  update workspace set revision = revision + 1 where id = w returning revision into r;
  select array_agg(n) into was from items_now(w, (select array_agg(id) from unnest(wanted))) n;
  update artifact a set folder_id = x."in", title = x.name, gone = x.gone, gone_at = case when x.gone then coalesce(a.gone_at, now()) end, moved_in = r from unnest(wanted) x where x.kind = 'artifact' and a.id = x.id and a.workspace_id = w;
  update folder f set parent_id = x."in", name = x.name, gone = x.gone, gone_at = case when x.gone then coalesce(f.gone_at, now()) end, moved_in = r from unnest(wanted) x where x.kind = 'folder' and f.id = x.id and f.workspace_id = w;
  insert into folder (workspace_id, id, parent_id, name, gone, moved_in) select w, x.id, x."in", x.name, x.gone, r from unnest(wanted) x where x.kind = 'folder' and not exists (select from unnest(was) b where b.id = x.id);
  if exists (select from folder f join folder p on p.id = f.parent_id where f.workspace_id = w and not f.gone and p.gone) or exists (select from artifact a join folder p on p.id = a.folder_id where a.workspace_id = w and not a.gone and p.gone) then raise exception 'not_empty'; end if;
  if (with recursive down as (select id, 1 as depth from folder where workspace_id = w and parent_id is null and not gone union all select f.id, depth + 1 from folder f join down on f.parent_id = down.id where f.workspace_id = w and not f.gone and depth < 12)
    select max(depth) > 10 from down) then raise exception 'too_deep'; end if;
  if (with recursive down as (select id from folder where workspace_id = w and parent_id is null and not gone union select f.id from folder f join down on f.parent_id = down.id where f.workspace_id = w and not f.gone)
    select count(*) from down) <> (select count(*) from folder where workspace_id = w and not gone) then raise exception 'inside_itself'; end if;
  insert into folder_change (workspace_id, revision, id, request_id, undoes, says, before, after) values (w, r, change, request, undone, why, coalesce((select jsonb_agg(to_jsonb(n)) from unnest(was) n), '[]'), (select jsonb_agg(to_jsonb(n)) from unnest(wanted) n)); return r;
end $$;
create function add_folder(w text, new_id text, called text, into_folder text, change text, request text) returns bigint language plpgsql as $$ begin perform hold(w);
  return put(w, array[('folder', new_id, into_folder, called, false)::item], -1, change, request, null, 'Made ' || called); end $$;
create function add_file(w text, file text, its_type text, called text, into_folder text, alone boolean, origin text, change text, request text) returns bigint language plpgsql as $$ begin perform hold(w);
  insert into artifact (workspace_id, id, type, title, gone, restricted, made_by, made_in, first_from) values (w, file, its_type, called, true, alone, me(), request, origin);
  insert into "grant" (id, artifact_id, person_id, role, made) values ('g_' || replace(gen_random_uuid()::text, '-', ''), file, me(), 4, true);
  return put(w, array[('artifact', file, into_folder, called, false)::item], 0, change, request, null, 'Made ' || called); end $$;
create function rename_item(w text, which text, called text, base bigint, change text, request text) returns bigint language plpgsql as $$ begin perform hold(w);
  if exists (select from artifact a where a.id = which and coalesce(role_on(a.id), 3) < 3) then raise exception 'not_allowed'; end if;
  return put(w, (select array_agg((n.kind, n.id, n."in", called, false)::item) from items_now(w, array[which]) n where not gone), base, change, request, null, 'Renamed to ' || called); end $$;
create function move_items(w text, ids text[], into_folder text, base bigint, change text, request text) returns bigint language plpgsql as $$ declare found item[]; begin perform hold(w);
  if (select count(distinct i) < count(*) from unnest(ids) i) then raise exception 'twice'; end if;
  select array_agg((n.kind, n.id, into_folder, n.name, false)::item) into found from items_now(w, ids) n where not n.gone and (n.kind = 'folder' or role_on(n.id) is not null);
  if coalesce(cardinality(found), 0) <> cardinality(ids) then raise exception 'not_found'; end if;
  return put(w, found, base, change, request, null, 'Moved ' || cardinality(ids) || ' items'); end $$;
create function remove_empty_folder(w text, which text, base bigint, change text, request text) returns bigint language plpgsql as $$ begin perform hold(w);
  if exists (select from folder where parent_id = which and not gone) or exists (select from artifact a where a.folder_id = which and not gone and role_on(a.id) is not null) then raise exception 'not_empty'; end if;
  return put(w, (select array_agg((n.kind, n.id, n."in", n.name, true)::item) from items_now(w, array[which]) n where kind = 'folder' and not gone), base, change, request, null, 'Removed a folder'); end $$;
create function in_folder(w text, which text) returns text[] language sql stable as $$
  with recursive down as (select id from folder where workspace_id = w and id = which and not gone union select f.id from folder f join down on f.parent_id = down.id where not f.gone)
  select array_agg(x order by x) from (select f.id || '@' || f.moved_in from down join folder f on f.id = down.id union all select a.id || '@' || a.moved_in || '@' || a.revision from artifact a join down on a.folder_id = down.id where not a.gone and role_on(a.id) is not null) y (x) $$;
create function bin_items(w text, approved text[], is_folder boolean, change text, request text) returns bigint language plpgsql as $$ declare now_there text[]; top text := split_part(approved[1], '@', 1); begin perform hold(w);
  if is_folder then select in_folder(w, (select f.id from folder f where f.id = any (select split_part(i, '@', 1) from unnest(approved) i) and (f.parent_id is null or not f.parent_id = any (select split_part(i, '@', 1) from unnest(approved) i)))) into now_there;
  else select array_agg(a.id || '@' || a.moved_in || '@' || a.revision order by a.id) into now_there from artifact a where a.id = any (select split_part(i, '@', 1) from unnest(approved) i) and not a.gone and role_on(a.id) is not null; end if;
  if now_there is distinct from (select array_agg(i order by i) from unnest(approved) i) then raise exception 'changed_since'; end if;
  return put(w, (select array_agg((n.kind, n.id, n."in", n.name, true)::item) from items_now(w, (select array_agg(split_part(i, '@', 1)) from unnest(approved) i)) n), 9e15::bigint, change, request, null, 'Moved to the bin'); end $$;
create function to_put_back(w text, which bigint) returns setof item language sql stable as $$
  with was as (select b.* from folder_change c, jsonb_populate_recordset(null::item, c.before) b where c.workspace_id = w and c.revision = which), became as (select x.* from folder_change c, jsonb_populate_recordset(null::item, c.after) x where c.workspace_id = w and c.revision = which)
  select x.kind, x.id, b."in", coalesce(b.name, x.name), coalesce(b.gone, true) from became x left join was b on b.id = x.id left join artifact a on a.id = x.id
  where x.kind = 'folder' or role_on(a.id) is not null or a.moved_in = which and exists (select from became g join was h on h.id = g.id where g.kind = 'folder' and g.gone and not h.gone and g.id = b."in") $$;
create function undo_change(w text, which bigint, change text, request text) returns bigint language plpgsql as $$ declare undone text; begin perform hold(w);
  select id into undone from folder_change c where c.workspace_id = w and c.revision = which;
  if exists (select from folder_change c, jsonb_populate_recordset(null::item, c.after) x where c.workspace_id = w and c.revision = which and x.kind = 'artifact' and role_on(x.id) is null and not exists (select from to_put_back(w, which) t where t.id = x.id)
     and not exists (select from jsonb_populate_recordset(null::item, c.before) b join jsonb_populate_recordset(null::item, c.after) g on g.id = b."in" and g.kind = 'folder' and g.gone where b.id = x.id)) then raise exception 'not_found'; end if;
  return put(w, (select array_agg(x) from to_put_back(w, which) x), which, change, request, undone, 'Took back a change'); end $$;
create function restore_item(w text, top text, change text, request text) returns bigint language plpgsql as $$ declare back item[]; home text; called text; n int := 1; which bigint; is_folder boolean; begin perform hold(w);
  select f.moved_in, true into which, is_folder from folder f where f.id = top and f.workspace_id = w and f.gone;
  if not found then select a.moved_in, false into which, is_folder from artifact a where a.id = top and a.workspace_id = w and a.gone and role_on(a.id) is not null; if not found then raise exception 'not_found'; end if;
    if role_on(top) < 4 then raise exception 'not_allowed'; end if; end if;
  if not is_folder then
    select a.folder_id, a.title into home, called from artifact a where a.id = top;
    if exists (select from folder where id = home and gone) then home := null; end if;
    return put(w, array[('artifact', top, home, called, false)::item], which, change, request, null, 'Brought back from the bin');
  end if;
  select array_agg(x) into back from to_put_back(w, which) x left join artifact a on a.id = x.id where x.kind = 'folder' or a.moved_in = which;
  select x."in", x.name into home, called from unnest(back) x where x.id = top and x.kind = 'folder'; if not found then raise exception 'not_found'; end if;
  if exists (select from folder where id = home and gone) then home := null; end if;
  while exists (select from folder where workspace_id = w and parent_id is not distinct from home and not gone and plain(name) = plain(case n when 1 then called else called || ' (' || n || ')' end)) loop n := n + 1; end loop;
  if n > 1 then called := called || ' (' || n || ')'; end if;
  return put(w, (select array_agg((x.kind, x.id, case when x.id = top then home else x."in" end, case when x.id = top then called else x.name end, false)::item) from unnest(back) x where x.kind = 'folder' or exists (select from unnest(back) f where f.kind = 'folder' and f.id = x."in")), which, change, request, null, 'Brought back from the bin'); end $$;
create function history_for(w text) returns table (revision bigint, id text) language sql stable as $$
  select c.revision, x.id from folder_change c, jsonb_populate_recordset(null::item, c.after) x left join artifact a on a.id = x.id where c.workspace_id = w and (x.kind = 'folder' or role_on(a.id) is not null) $$;
