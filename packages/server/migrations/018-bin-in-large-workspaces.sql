create or replace function bin_items(w text, approved text[], is_folder boolean, change text, request text) returns bigint language plpgsql as $$
declare now_there text[]; ids text[] := array(select split_part(i, '@', 1) from unnest(approved) i); begin perform hold(w);
  if is_folder then select in_folder(w, (select f.id from folder f where f.id = any (ids) and (f.parent_id is null or not f.parent_id = any (ids)))) into now_there;
  else select array_agg(a.id || '@' || a.moved_in || '@' || a.revision order by a.id) into now_there from artifact a where a.id = any (ids) and not a.gone and role_on(a.id) is not null; end if;
  if now_there is distinct from (select array_agg(i order by i) from unnest(approved) i) then raise exception 'changed_since'; end if;
  return put(w, (select array_agg((n.kind, n.id, n."in", n.name, true)::item) from items_now(w, ids) n), 9e15::bigint, change, request, null, 'Moved to the bin'); end $$;
