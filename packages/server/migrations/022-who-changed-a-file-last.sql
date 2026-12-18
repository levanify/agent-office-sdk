create function lately(which text) returns table (changed_at timestamptz, changed_by text, changed_app text, review text) language sql stable as $$
  select a.changed_at, case when m.may then case c.via when 'system' then 'Agent Office' else p.name end end,
    case when m.may and (case when a.revision = 0 then s.kind = 'agent' else c.via = 'agent' end) then s.app_name end,
    case when m.may then (select d.id from draft_file f join draft d on d.id = f.draft_id where f.artifact_id = a.id and d.state = 'review' order by d.touched_at desc, d.id limit 1) end
  from artifact a cross join lateral (select coalesce(max(g.role), 0) >= 3 as may from my_grants() g where g.artifact_id = a.id or (not a.restricted and g.workspace_id = a.workspace_id)) m
    left join change c on c.artifact_id = a.id and c.branch = 'main' and c.revision = a.revision
    left join request r on r.id = case when a.revision = 0 then a.made_in else c.request_id end
    left join session s on s.id = r.session_id left join person p on p.id = r.person_id
  where a.id = which $$;
