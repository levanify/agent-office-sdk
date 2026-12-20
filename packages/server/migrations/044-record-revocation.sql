create function door.mark_revocation() returns trigger language plpgsql set search_path = '' as $$
begin
  perform pg_catalog.set_config('office.taken_away', 'yes', true);
  return null;
end $$;
revoke all on function door.mark_revocation() from public;
create trigger mark_revocation after insert on taken_away for each row execute function door.mark_revocation();
