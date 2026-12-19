alter table artifact add column typing jsonb not null default '{}';
grant select (id, organisation_id, typing), update (typing) on artifact to office_gate;
grant create on schema door to office_gate;
set role office_gate;
create function door.stopped_typing(organisation text, file text, holds text[]) returns void language sql security definer set search_path = '' as $$
  update public.artifact set typing = typing - holds where organisation_id = organisation and id = file and typing ?| holds $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.stopped_typing(text, text, text[]) from public;
grant execute on function door.stopped_typing(text, text, text[]) to office_work;
