alter table folder_change alter column undoes type text[] using case when undoes is null then '{}' else array[undoes] end;
alter table folder_change alter column undoes set default '{}', alter column undoes set not null;
create index folder_change_undoes on folder_change using gin (undoes);
alter table approval add column instead jsonb;

drop function undo_change(text, bigint, text, text);
drop function put(text, item[], bigint, text, text, text, text);
create function put(w text, wanted item[], base bigint, change text, request text, undone text[], why text) returns bigint language plpgsql as $$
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
  insert into folder_change (workspace_id, revision, id, request_id, undoes, says, before, after) values (w, r, change, request, coalesce(undone, '{}'), why, coalesce((select jsonb_agg(to_jsonb(n)) from unnest(was) n), '[]'), (select jsonb_agg(to_jsonb(n)) from unnest(wanted) n)); return r;
end $$;
create function undoing(w text, which bigint[]) returns table (back item, stands boolean, hidden boolean, with_folder boolean) language sql stable as $$
  with moves as (select c.revision, x.id, (select b from jsonb_populate_recordset(null::item, c.before) b where b.id = x.id) as was, x as became from folder_change c, jsonb_populate_recordset(null::item, c.after) x where c.workspace_id = w and c.revision = any (which)),
  linked as (select m.*, lag(m.became) over one as had, row_number() over one = 1 as is_first from moves m window one as (partition by m.id order by m.revision)),
  items as (select l.id, (array_agg(l.was order by l.revision))[1] as was, (array_agg(l.became order by l.revision desc))[1] as became, bool_and(l.is_first or l.had is not distinct from l.was) as unbroken from linked l group by l.id)
  select ((i.became).kind, i.id, (i.was)."in", coalesce((i.was).name, (i.became).name), coalesce((i.was).gone, true))::item, i.unbroken and n is not distinct from i.became, (i.became).kind = 'artifact' and role_on(i.id) is null,
    exists (select from items f where (f.became).kind = 'folder' and (f.became).gone and f.id = (i.was)."in")
  from items i left join items_now(w, (select array_agg(id) from items)) n on n.id = i.id $$;
create function undo_changes(w text, which bigint[], change text, request text) returns bigint language plpgsql as $$ begin perform hold(w);
  if exists (select from undoing(w, which) u where u.hidden and not u.with_folder) then raise exception 'not_found'; end if;
  if exists (select from undoing(w, which) u where not u.stands and not u.hidden) then raise exception 'changed_since'; end if;
  return put(w, (select array_agg(u.back) from undoing(w, which) u where u.stands), 9e15::bigint, change, request, (select array_agg(c.id order by c.revision) from folder_change c where c.workspace_id = w and c.revision = any (which)),
    case when cardinality(which) = 1 then 'Took back a change' else 'Took back ' || cardinality(which) || ' changes' end); end $$;
