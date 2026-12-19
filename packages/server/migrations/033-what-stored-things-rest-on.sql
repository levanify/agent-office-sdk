alter table export add column draft_id text, add foreign key (organisation_id, draft_id) references draft (organisation_id, id) on delete cascade;
alter table source_use add column branch text not null default 'main', add column still_cited boolean not null default true;
alter table source_use drop constraint source_use_pkey, add primary key (organisation_id, source_id, artifact_id, branch);
grant update (still_cited) on source_use to office_rows;
alter table approval add column rests jsonb not null default '[]';

create function draft_opens(made_by text, state text, allowed jsonb) returns boolean language sql stable as $$
  select made_by = (select me()) or (state in ('review', 'merged') and not exists (select from jsonb_array_elements(allowed) a where role_on(a ->> 'source') is null and not jsonb_exists(a -> 'people', (select me())))) $$;
create function still_opens(which text, in_draft text, at_least integer) returns boolean language plpgsql stable as $$ declare has integer; begin
  if which like 'w\_%' then return coalesce(role_in(which) >= at_least, false); end if;
  has := role_on(which);
  if has is null or has < at_least or (in_draft is not null and has < 3) then return false; end if;
  if has < 4 and (select a.gone from artifact a where a.id = which) then return false; end if;
  return in_draft is null or exists (select from draft_file f join draft d on d.id = f.draft_id where f.draft_id = in_draft and f.artifact_id = which and draft_opens(d.made_by, d.state, d.allowed)); end $$;
create function session_stands(which text) returns boolean language sql stable as $$
  select exists (select from session s join member m on m.person_id = s.person_id where s.id = which and s.ended_at is null and m.left_at is null and (s.signed_with is not null or s.ends_at > now())) $$;
create function approval_now(state text, ends_at timestamptz, asked_in text) returns text language sql stable as $$
  select case when state <> 'waiting' then state when ends_at < now() then 'expired' when not session_stands(asked_in) then 'withdrawn' else state end $$;

grant create on schema door to office_gate;
set role office_gate;
create function door.invite_stands(org text, which text) returns boolean language sql stable security definer set search_path = '' as $$
  select exists (select from public.invite i where i.organisation_id = org and i.id = which and (i.becomes is not null or exists (select from public.member m where m.organisation_id = i.organisation_id and m.person_id = i.invited_by and m.administrator and m.left_at is null))) $$;
create or replace function door.invitation(invite_key text) returns table (organisation text, email text) language sql stable security definer set search_path = '' as $$
  select o.name, i.email from public.invite i join public.organisation o on o.id = i.organisation_id where i.key_print = door.print(invite_key) and i.used_at is null and i.ends_at > now() and door.invite_stands(i.organisation_id, i.id) $$;
create or replace function door.set_password(invite_or_first_key text, its_email text, its_subject text, its_salt text, its_hash text) returns void language plpgsql security definer set search_path = '' as $$ begin
  if not exists (select from public.invite i where i.key_print = door.print(invite_or_first_key) and i.used_at is null and i.ends_at > now() and i.email = lower(its_email) and door.invite_stands(i.organisation_id, i.id)) then
    update public.first_use f set used_at = now() where f.key_print = door.print(invite_or_first_key) and f.used_at is null; if not found then raise exception 'not_found'; end if;
  end if;
  if exists (select from public.password p join public.identity i on i.issuer = 'local' and i.subject = p.subject join public.member m on m.person_id = i.person_id and m.left_at is null where p.email = lower(its_email)) then raise exception 'taken'; end if;
  delete from public.password p where p.email = lower(its_email);
  insert into public.password values (lower(its_email), its_subject, its_salt, its_hash); end $$;
create or replace function door.accept_invite(arrival_key text, invite_key text) returns text language plpgsql security definer set search_path = '' as $$ declare a record; i record; begin
  select * into a from public.arrival x where x.key_print = door.print(arrival_key) and x.used_at is null and x.ends_at > now();
  if not found then raise exception 'no_session'; end if;
  select * into i from public.invite x where x.key_print = door.print(invite_key) and x.used_at is null and x.ends_at > now() for update;
  if not found or not a.email_checked or i.email <> a.email or not door.invite_stands(i.organisation_id, i.id) then raise exception 'not_found'; end if;
  if i.becomes is not null and i.becomes <> a.person_id then
    if exists (select from public.member m where m.person_id = a.person_id) then raise exception 'belongs_elsewhere'; end if;
    if exists (select from public.identity d where d.person_id = i.becomes) then raise exception 'not_found'; end if;
    update public.identity d set person_id = i.becomes where d.person_id = a.person_id;
    update public.arrival r set person_id = i.becomes where r.person_id = a.person_id;
    delete from public.person p where p.id = a.person_id;
    update public.person p set email = a.email where p.id = i.becomes;
    a.person_id := i.becomes;
  end if;
  insert into public.member as m (organisation_id, person_id, administrator) values (i.organisation_id, a.person_id, i.administrator)
    on conflict (organisation_id, person_id) do update set left_at = null, joined_at = case when m.left_at is null then m.joined_at else now() end, administrator = excluded.administrator or m.administrator and m.left_at is null;
  update public.invite set used_by = a.person_id, used_at = now(), used_issuer = (select string_agg(distinct d.issuer, ', ') from public.identity d where d.person_id = a.person_id) where organisation_id = i.organisation_id and id = i.id;
  return i.organisation_id; end $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.invite_stands(text, text) from public;
