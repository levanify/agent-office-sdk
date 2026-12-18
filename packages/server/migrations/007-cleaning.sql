alter table job drop constraint job_check;
alter table job add check ((session_id is null) = (what in ('refresh links', 'refresh search', 'empty the bin', 'save a snapshot', 'close old drafts', 'clean up', 'remove lost files')));

drop policy mine on sent;
drop policy mine on upload;
drop policy mine on export;
create policy mine on sent as restrictive to office_app using (person_id = (select me())) with check (person_id = (select me()));
create policy mine on upload as restrictive to office_app using (person_id = (select me())) with check (person_id = (select me()) and session_id = (select my_session()));
create policy mine on export as restrictive to office_app using (person_id = (select me())) with check (person_id = (select me()));
grant delete on upload, export, request to office_work;

create index export_ends on export (organisation_id, ends_at);
create index upload_ends on upload (organisation_id, ends_at);
create index look_at on look (organisation_id, at);
create index sent_at on sent (organisation_id, at);
create index job_done on job (organisation_id, done_at) where done_at is not null;
create index request_started on request (organisation_id, started_at);
create index request_of on request (organisation_id, session_id);
create index change_session on change (organisation_id, session_id);
create index draft_request on draft (organisation_id, request_id);
create index approval_request on approval (organisation_id, request_id);
create index approval_session on approval (organisation_id, session_id);
create index folder_change_request on folder_change (organisation_id, request_id);

create policy door on request for select to office_gate using (true);
create policy door on change for select to office_gate using (true);
create policy door on approval for select to office_gate using (true);
create policy door on access_change for select to office_gate using (true);
grant select on request, change, approval, access_change to office_gate;
grant insert on job to office_gate;
grant delete on session, invite, client to office_gate;
grant create on schema door to office_gate;
set role office_gate;
create function door.clean_up() returns void language plpgsql security definer set search_path = '' as $$ begin
  if not pg_try_advisory_xact_lock(hashtext('office clean up')) then return; end if;
  delete from public.code where ends_at < now() - interval '1 day';
  delete from public.arrival a where a.ends_at < now() - interval '1 day' and not exists (select from public.code c where c.arrival_id = a.id);
  delete from public.signed_once where ends_at < now() - interval '1 hour';
  delete from public.invite where used_at is null and ends_at < now() - interval '30 days';
  delete from public.session s where coalesce(s.ended_at, s.ends_at) < now() - interval '30 days'
    and not exists (select from public.request x where x.organisation_id = s.organisation_id and x.session_id = s.id) and not exists (select from public.change x where x.organisation_id = s.organisation_id and x.session_id = s.id)
    and not exists (select from public.approval x where x.organisation_id = s.organisation_id and x.session_id = s.id) and not exists (select from public.access_change x where x.organisation_id = s.organisation_id and x.session_id = s.id)
    and not exists (select from public.upload x where x.organisation_id = s.organisation_id and x.session_id = s.id) and not exists (select from public.export x where x.organisation_id = s.organisation_id and x.session_id = s.id)
    and not exists (select from public.job x where x.organisation_id = s.organisation_id and x.session_id = s.id);
  delete from public.client c where c.made_at < now() - interval '90 days' and not exists (select from public.session s where s.client_id = c.id) and not exists (select from public.code x where x.client_id = c.id);
  insert into public.job (organisation_id, id, what, due_at) select o.id, door.fresh_id('j_'), w.what, now() + w.later from public.organisation o, (values ('clean up', interval '0'), ('remove lost files', interval '1 day')) w (what, later) on conflict do nothing;
end $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.clean_up() from public;
grant execute on function door.clean_up() to office_work;
