alter table installation add column outside_number bigint not null default 0, add column outside_print text not null default '';
create table taken_away (
  organisation_id text not null, number bigint generated always as identity primary key, what text not null, about text not null, whose text, role integer, at timestamptz not null default now());
alter table taken_away enable row level security;

create function door.note_taken(org text, its_what text, its_about text, its_whose text, its_role integer) returns void language plpgsql security definer set search_path = '' as $$ begin
  if exists (select from public.organisation o where o.id = org and o.closed_for in ('deleting', 'arriving')) then return; end if;
  insert into public.taken_away (organisation_id, what, about, whose, role) values (org, its_what, its_about, its_whose, its_role);
  raise notice 'taken_away'; end $$;
create function door.member_taken() returns trigger language plpgsql security definer set search_path = '' as $$ begin
  if old.left_at is null and new.left_at is not null then perform door.note_taken(old.organisation_id, 'left', old.person_id, null, null);
  elsif old.administrator and not new.administrator then perform door.note_taken(old.organisation_id, 'administrator', old.person_id, null, null); end if;
  return null; end $$;
create function door.team_member_taken() returns trigger language plpgsql security definer set search_path = '' as $$ begin
  perform door.note_taken(old.organisation_id, 'team_member', old.team_id, old.person_id, null); return null; end $$;
create function door.grant_taken() returns trigger language plpgsql security definer set search_path = '' as $$ declare its_about text := coalesce(old.workspace_id, old.artifact_id); its_whose text := coalesce(old.person_id, old.team_id, 'everyone'); begin
  if tg_op = 'UPDATE' then if new.role < old.role then perform door.note_taken(old.organisation_id, 'role', its_about, its_whose, new.role); end if;
  elsif old.artifact_id is null or exists (select from public.artifact a where a.organisation_id = old.organisation_id and a.id = old.artifact_id) then perform door.note_taken(old.organisation_id, 'grant', its_about, its_whose, null); end if;
  return null; end $$;
create function door.artifact_taken() returns trigger language plpgsql security definer set search_path = '' as $$ begin
  if tg_op = 'DELETE' then perform door.note_taken(old.organisation_id, 'file', old.id, null, null); return null; end if;
  if new.restricted and not old.restricted then perform door.note_taken(old.organisation_id, 'restricted', old.id, null, null); end if;
  if new.workspace_id <> old.workspace_id then perform door.note_taken(old.organisation_id, 'file_moved', old.id, new.workspace_id, null); end if;
  return null; end $$;
create function door.key_taken() returns trigger language plpgsql security definer set search_path = '' as $$ begin
  perform door.note_taken(old.organisation_id, 'key', old.id, null, null); return null; end $$;
create function door.organisation_taken() returns trigger language plpgsql security definer set search_path = '' as $$ begin
  insert into public.taken_away (organisation_id, what, about) values (old.id, case coalesce(new.closed_for, '') when 'deleting' then 'deleted' when 'moved' then 'moved' else 'back' end, old.id);
  raise notice 'taken_away'; return null; end $$;
create function door.hand_outside() returns jsonb language plpgsql security definer set search_path = '' as $$ declare known jsonb; taken jsonb; begin
  perform pg_advisory_xact_lock(hashtext('office outside list'));
  select jsonb_build_object('number', i.outside_number, 'print', i.outside_print) into known from public.installation i;
  with gone as (delete from public.taken_away returning *)
    select coalesce(jsonb_agg(jsonb_build_object('what', g.what, 'organisation', g.organisation_id, 'about', g.about, 'whose', g.whose, 'role', g.role, 'at', g.at) order by g.number), '[]') into taken from gone g;
  return jsonb_build_object('known', known, 'taken', taken); end $$;
create function door.known_outside(its_number bigint, its_print text) returns void language sql security definer set search_path = '' as $$ update public.installation set outside_number = its_number, outside_print = its_print $$;

revoke all on function door.note_taken(text, text, text, text, integer), door.member_taken(), door.team_member_taken(), door.grant_taken(), door.artifact_taken(), door.key_taken(), door.organisation_taken(), door.hand_outside(), door.known_outside(bigint, text) from public;
grant execute on function door.hand_outside(), door.known_outside(bigint, text) to office_app, office_door, office_work;

create trigger taken after update of left_at, administrator on member for each row execute function door.member_taken();
create trigger taken after delete on team_member for each row execute function door.team_member_taken();
create trigger taken after delete or update of role on "grant" for each row execute function door.grant_taken();
create trigger taken after delete or update of restricted, workspace_id on artifact for each row execute function door.artifact_taken();
create trigger taken after update of ended_at on signing_key for each row when (old.ended_at is null and new.ended_at is not null) execute function door.key_taken();
create trigger taken after update of closed_for on organisation for each row
  when ((new.closed_for in ('deleting', 'moved') and new.closed_for is distinct from old.closed_for and old.closed_for is distinct from 'arriving') or (old.closed_for in ('arriving', 'moved') and new.closed_for is null)) execute function door.organisation_taken();
