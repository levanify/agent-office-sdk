create function care_for_links() returns trigger language plpgsql as $$
begin
  if exists (select from link l where l.source_id = new.id) then
    insert into job (id, what, about, due_at) values ('j_' || replace(gen_random_uuid()::text, '-', ''), 'refresh links', new.id, now()) on conflict do nothing;
  end if;
  return null;
end $$;
create trigger links_follow after update of gone on artifact for each row when (old.gone is distinct from new.gone) execute function care_for_links();
