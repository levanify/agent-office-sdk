create table move_out (
  organisation_id text primary key default here() references organisation (id) on delete cascade, code text not null, asked_by text not null default me(), asked_at timestamptz not null default now(), goes_from timestamptz not null,
  archive text, opening text, receipt text);
create table move_in (
  organisation_id text primary key references organisation (id) on delete cascade, archive text not null, opening_print text not null, receipt text not null, opened_at timestamptz);
alter table move_out enable row level security;
alter table move_in enable row level security;
create policy own on move_out to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()) and asked_by = (select me()));
create policy door on move_in for select to office_gate using (true);
grant select (organisation_id, asked_by, asked_at, goes_from), insert (code, goes_from), delete on move_out to office_rows;
alter table invite add column becomes text, add foreign key (organisation_id, becomes) references member (organisation_id, person_id);
grant delete, update (email) on person to office_gate;
grant update (person_id) on identity to office_gate;

grant create on schema door to office_gate;
set role office_gate;
create or replace function door.accept_invite(arrival_key text, invite_key text) returns text language plpgsql security definer set search_path = '' as $$ declare a record; i record; begin
  select * into a from public.arrival x where x.key_print = door.print(arrival_key) and x.used_at is null and x.ends_at > now();
  if not found then raise exception 'no_session'; end if;
  select * into i from public.invite x where x.key_print = door.print(invite_key) and x.used_at is null and x.ends_at > now() for update;
  if not found or not a.email_checked or i.email <> a.email then raise exception 'not_found'; end if;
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
create or replace function door.close_again(org text, why text, at timestamptz) returns void language plpgsql security definer set search_path = '' as $$ begin
  perform door.alone_with(org);
  update public.organisation set closed_at = at, closed_for = why where id = org and closed_for is distinct from why and coalesce(closed_for, '') not in ('deleting', 'arriving');
  if found then perform door.ask_to_look(org); end if; end $$;
reset role;
revoke create on schema door from office_gate;

create function door.in_order() returns table (place integer, name text) language plpgsql stable set search_path = '' as $$ declare done oid[] := '{}'; next oid; begin
  place := 0;
  loop
    select c.oid into next from pg_catalog.pg_class c join pg_catalog.pg_attribute a on a.attrelid = c.oid and a.attname = 'organisation_id' and not a.attisdropped
      where c.relkind = 'r' and c.relnamespace = 'public'::regnamespace and c.oid <> all (done)
        and not exists (select from pg_catalog.pg_constraint k join pg_catalog.pg_attribute b on b.attrelid = k.confrelid and b.attname = 'organisation_id' where k.contype = 'f' and k.conrelid = c.oid and k.confrelid <> c.oid and k.confrelid <> all (done)) order by c.relname limit 1;
    exit when next is null;
    done := done || next; place := place + 1; name := (select c.relname from pg_catalog.pg_class c where c.oid = next);
    return next;
  end loop; end $$;
revoke all on function door.in_order() from public;
