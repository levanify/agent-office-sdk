create function door.tell_servers() returns trigger language plpgsql set search_path = '' as $$ begin
  perform pg_notify('office_access', case when tg_op = 'DELETE' then to_jsonb(old) else to_jsonb(new) end ->> tg_argv[0]); return null; end $$;

create trigger told after update of left_at, administrator on member for each row execute function door.tell_servers('organisation_id');
create trigger told after insert or update or delete on team_member for each row execute function door.tell_servers('organisation_id');
create trigger told after insert on "grant" for each row when (not new.made) execute function door.tell_servers('organisation_id');
create trigger told_again after update or delete on "grant" for each row execute function door.tell_servers('organisation_id');
create trigger told after update of restricted, workspace_id, gone on artifact for each row
  when (new.restricted is distinct from old.restricted or new.workspace_id is distinct from old.workspace_id or new.gone is distinct from old.gone) execute function door.tell_servers('organisation_id');
create trigger told_again after delete on artifact for each row execute function door.tell_servers('organisation_id');
create trigger told after update of ended_at on session for each row when (old.ended_at is null and new.ended_at is not null) execute function door.tell_servers('organisation_id');
create trigger told after update of closed_for on organisation for each row when (new.closed_for is distinct from old.closed_for) execute function door.tell_servers('id');
