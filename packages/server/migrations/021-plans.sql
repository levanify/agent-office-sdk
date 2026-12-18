create table plan (
  organisation_id text primary key references organisation (id) on delete cascade, name text not null check (name <> ''),
  files integer check (files > 0), people integer check (people > 0), agent_work integer check (agent_work > 0), requests integer check (requests > 0),
  waits boolean not null default false, ends_at timestamptz);
create table agent_work (organisation_id text not null references organisation (id) on delete cascade, day date not null, used integer not null, primary key (organisation_id, day));
create table service_work (day date primary key, used integer not null);
do $$ declare t text; begin
  foreach t in array array['plan', 'agent_work', 'service_work'] loop
    execute format('alter table %I enable row level security', t);
    execute format('create policy door on %I to office_gate using (true) with check (true)', t);
    execute format('grant select, insert, update, delete on %I to office_gate', t);
  end loop;
end $$;
grant select (organisation_id, gone) on artifact to office_gate;
create index not_gone on artifact (organisation_id) where not gone;

alter type door.entered add attribute plan text, add attribute plan_ends_at timestamptz, add attribute requests integer;
grant create on schema door to office_gate;
set role office_gate;
create or replace function door.enter(key text) returns door.entered language plpgsql security definer set search_path = '' as $$ declare found_one door.entered; begin
  select s.organisation_id, o.name, s.person_id, p.name, p.colour, s.id, s.app, s.app_name, s.kind, s.only_reads, s.resource, m.administrator and s.signed_with is null, (select generation from public.installation), s.ends_at, l.name, l.ends_at, l.requests into found_one
    from public.session s join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id join public.organisation o on o.id = s.organisation_id join public.person p on p.id = s.person_id left join public.plan l on l.organisation_id = s.organisation_id
    where s.key_print = door.print(key) and s.ended_at is null and s.ends_at > now() and s.key_ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if;
  perform door.open(found_one.organisation_id, found_one.person_id, found_one.session_id); return found_one; end $$;
create or replace function door.enter_with(address_key text) returns door.entered language plpgsql security definer set search_path = '' as $$ declare found_one door.entered; its_org text; its_session text; begin
  select x.organisation_id, x.session_id into its_org, its_session from (select organisation_id, session_id from public.upload where key_print = door.print(address_key) and ends_at > now()
    union all select organisation_id, session_id from public.export where key_print = door.print(address_key) and ends_at > now()) x;
  select s.organisation_id, o.name, s.person_id, p.name, p.colour, s.id, s.app, s.app_name, s.kind, s.only_reads, s.resource, m.administrator and s.signed_with is null, (select generation from public.installation), s.ends_at, l.name, l.ends_at, l.requests into found_one
    from public.session s join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id join public.organisation o on o.id = s.organisation_id join public.person p on p.id = s.person_id left join public.plan l on l.organisation_id = s.organisation_id
    where s.organisation_id = its_org and s.id = its_session and s.ended_at is null and s.ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if;
  perform door.open(found_one.organisation_id, found_one.person_id, found_one.session_id); return found_one; end $$;

create function door.put_plan(org text, its_name text, its_files integer, its_people integer, its_agent_work integer, its_requests integer, its_waits boolean, its_end timestamptz) returns void language sql security definer set search_path = '' as $$
  insert into public.plan values (org, its_name, its_files, its_people, its_agent_work, its_requests, its_waits, its_end)
    on conflict (organisation_id) do update set name = its_name, files = its_files, people = its_people, agent_work = its_agent_work, requests = its_requests, waits = its_waits, ends_at = its_end $$;
create function door.keep_files_within() returns trigger language plpgsql security definer set search_path = '' as $$ declare most integer; begin
  select l.files into most from public.plan l where l.organisation_id = new.organisation_id and l.files is not null for update;
  if found and (select count(*) from (select from public.artifact a where a.organisation_id = new.organisation_id and not a.gone limit most + 1) x) > most then raise exception 'files_full:%', most; end if;
  return null; end $$;
create function door.keep_people_within() returns trigger language plpgsql security definer set search_path = '' as $$ declare most integer; begin
  select l.people into most from public.plan l where l.organisation_id = new.organisation_id and l.people is not null for update;
  if found and (select count(*) from public.member m where m.organisation_id = new.organisation_id and m.left_at is null) + (tg_table_name = 'invite')::int > most then raise exception 'people_full:%', most; end if;
  return null; end $$;
create function door.count_agent_work(more integer, all_trials integer) returns void language plpgsql security definer set search_path = '' as $$
declare org text := (door.context())[1]; today date := (now() at time zone 'utc')::date; most integer; its_waits boolean; begin
  select l.agent_work, l.waits into most, its_waits from public.plan l where l.organisation_id = org;
  if more = 0 then
    if most <= (select w.used from public.agent_work w where w.organisation_id = org and w.day = today) then raise exception 'agents_done:%', most; end if;
    if its_waits and all_trials <= (select w.used from public.service_work w where w.day = today) then raise exception 'trials_done'; end if;
    return;
  end if;
  if most is not null then
    insert into public.agent_work as w values (org, today, more) on conflict (organisation_id, day) do update set used = w.used + more where w.used < most;
    if not found then raise exception 'agents_done:%', most; end if;
  end if;
  if its_waits and all_trials is not null then
    insert into public.service_work as w values (today, more) on conflict (day) do update set used = w.used + more where w.used < all_trials;
    if not found then raise exception 'trials_done'; end if;
  end if; end $$;
create function door.forget_old_work() returns void language sql security definer set search_path = '' as $$
  delete from public.agent_work where day < current_date - 30; delete from public.service_work where day < current_date - 30 $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.put_plan(text, text, integer, integer, integer, integer, boolean, timestamptz), door.keep_files_within(), door.keep_people_within(), door.count_agent_work(integer, integer), door.forget_old_work() from public;
grant execute on function door.put_plan(text, text, integer, integer, integer, integer, boolean, timestamptz) to office_door, office_work;
grant execute on function door.count_agent_work(integer, integer) to office_app;
grant execute on function door.forget_old_work() to office_work;
create trigger keep_files_within after insert on artifact for each row when (not new.gone) execute function door.keep_files_within();
create trigger keep_files_within_again after update of gone on artifact for each row when (old.gone and not new.gone) execute function door.keep_files_within();
create trigger keep_people_within after insert on member for each row when (new.left_at is null) execute function door.keep_people_within();
create trigger keep_people_within_again after update of left_at on member for each row when (old.left_at is not null and new.left_at is null) execute function door.keep_people_within();
create trigger keep_people_within_by_invite after insert on invite for each row execute function door.keep_people_within();
