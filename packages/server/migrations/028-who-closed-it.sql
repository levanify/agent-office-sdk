alter table organisation add column closed_by text;
grant update (closed_by) on organisation to office_gate;
grant select (organisation_id, asked_by) on move_out to office_gate;
create policy door on move_out for select to office_gate using (true);

grant create on schema door to office_gate;
set role office_gate;
create function door.who_closed(org text) returns text language sql stable security definer set search_path = '' as $$
  select p.name from public.organisation o left join public.move_out m on m.organisation_id = o.id and o.closed_for = 'moved' join public.person p on p.id = coalesce(m.asked_by, o.closed_by) where o.id = org $$;
create or replace function door.only_if_open(org text) returns void language plpgsql security definer set search_path = '' as $$ declare o record; begin
  perform pg_advisory_xact_lock_shared(hashtextextended('open ' || org, 0));
  select x.name, x.closed_for, x.closed_at into o from public.organisation x where x.id = org;
  if o.closed_for = 'copying' then raise exception 'moving'; end if;
  if o.closed_for is not null then raise exception 'no_session:%', json_build_object('name', o.name, 'why', o.closed_for, 'at', floor(extract(epoch from o.closed_at) * 1000), 'by', door.who_closed(org)); end if; end $$;
drop function door.closed_of(text);
create function door.closed_of(arrival_key text) returns table (id text, name text, closed_for text, closed_at timestamptz, closed_by text, administrator boolean) language sql stable security definer set search_path = '' as $$
  select o.id, o.name, o.closed_for, o.closed_at, door.who_closed(o.id), m.administrator from public.arrival a join public.member m on m.person_id = a.person_id and m.left_at is null join public.organisation o on o.id = m.organisation_id
  where a.key_print = door.print(arrival_key) and a.used_at is null and a.ends_at > now() and a.organisation_id is null and o.closed_for in ('asked', 'ended', 'copying', 'moved') order by o.name $$;
create or replace function door.reopen(org text, at timestamptz) returns void language plpgsql security definer set search_path = '' as $$ declare since timestamptz; begin
  select o.closed_at into since from public.organisation o where o.id = org and o.closed_for <> 'deleting' for update;
  if not found then raise exception 'not_found'; end if;
  update public.artifact set gone_at = gone_at + (at - since) where organisation_id = org and gone and gone_at is not null;
  update public.folder set gone_at = gone_at + (at - since) where organisation_id = org and gone and gone_at is not null;
  update public.organisation set closed_at = null, closed_for = null, closed_by = null where id = org; end $$;
create or replace function door.ask_to_delete(at timestamptz) returns void language plpgsql security definer set search_path = '' as $$ declare c text[] := door.context(); begin
  if not exists (select from public.session s join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id where s.organisation_id = c[1] and s.id = c[3] and s.kind = 'web' and s.signed_with is null and m.administrator and m.left_at is null) then raise exception 'not_allowed'; end if;
  perform door.close_organisation('asked', at);
  update public.organisation set closed_by = c[2] where id = c[1];
  perform door.ask_to_look(c[1]); end $$;
create function door.plan_and_use() returns table (plan text, most_files integer, most_people integer, most_agent_work integer, ends_at timestamptz, files integer, people integer, agent_work integer) language sql stable security definer set search_path = '' as $$
  select l.name, l.files, l.people, l.agent_work, l.ends_at, (select count(*)::integer from public.artifact a where a.organisation_id = o.id and not a.gone), (select count(*)::integer from public.member m where m.organisation_id = o.id and m.left_at is null),
    coalesce((select w.used from public.agent_work w where w.organisation_id = o.id and w.day = (now() at time zone 'utc')::date), 0)
  from public.organisation o left join public.plan l on l.organisation_id = o.id where o.id = (door.context())[1] $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.who_closed(text), door.closed_of(text), door.plan_and_use() from public;
grant execute on function door.closed_of(text) to office_door;
grant execute on function door.plan_and_use() to office_app;
