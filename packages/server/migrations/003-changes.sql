create table request (
  organisation_id text not null default here() references organisation, id text not null, session_id text not null default my_session(), person_id text not null default me(), started_at timestamptz not null default now(), closed_at timestamptz, looks integer not null default 0,
  primary key (organisation_id, id),
  foreign key (organisation_id, session_id) references session (organisation_id, id));
alter table folder_change add foreign key (organisation_id, request_id) references request (organisation_id, id);
alter table artifact add foreign key (organisation_id, made_in) references request (organisation_id, id);
create table look (
  organisation_id text not null default here(), request_id text not null, number integer not null, after integer[] not null, marks jsonb not null, at timestamptz not null default now(),
  primary key (organisation_id, request_id, number),
  foreign key (organisation_id, request_id) references request (organisation_id, id));
create table draft (
  organisation_id text not null default here(), id text not null, made_by text not null default me(), session_id text not null default my_session(), request_id text, state text not null default 'private' check (state in ('private', 'review', 'merged', 'closed')), why text not null default '',
  made_at timestamptz not null default now(), touched_at timestamptz not null default now(), allowed jsonb not null default '[]',
  primary key (organisation_id, id),
  foreign key (organisation_id, made_by) references member (organisation_id, person_id),
  foreign key (organisation_id, request_id) references request (organisation_id, id));
create table draft_file (
  organisation_id text not null default here(), draft_id text not null, artifact_id text not null, began_at bigint not null, revision bigint not null default 0,
  primary key (organisation_id, draft_id, artifact_id),
  foreign key (organisation_id, draft_id) references draft (organisation_id, id) on delete cascade,
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id));
create index drafts_of on draft_file (organisation_id, artifact_id);
create table change (
  organisation_id text not null default here(), artifact_id text not null, branch text not null default 'main', revision bigint not null, id text not null, change_id text not null,
  person_id text not null, via text not null check (via in ('web', 'host_view', 'agent', 'merge', 'system')), session_id text not null, connection text not null, request_id text not null, undoes text[] not null default '{}', says text not null default '',
  at timestamptz not null default now(), moved integer not null, recorded bytea not null, relied jsonb,
  primary key (organisation_id, artifact_id, branch, revision), unique (organisation_id, id),
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id),
  foreign key (organisation_id, person_id) references member (organisation_id, person_id),
  foreign key (organisation_id, session_id) references session (organisation_id, id),
  foreign key (organisation_id, request_id) references request (organisation_id, id));
create index change_of on change (organisation_id, request_id);
create index change_undoes on change using gin (undoes);
create table snapshot (
  organisation_id text not null default here(), artifact_id text not null, revision bigint not null, path text not null, size bigint not null, at timestamptz not null default now(),
  primary key (organisation_id, artifact_id, revision), foreign key (organisation_id, artifact_id) references artifact (organisation_id, id));
create table sent (
  organisation_id text not null default here(), person_id text not null default me(), app text not null, change_id text not null, print text not null, did jsonb not null, at timestamptz not null default now(),
  primary key (organisation_id, person_id, app, change_id));
create table approval (
  organisation_id text not null default here(), id text not null, person_id text not null default me(), session_id text not null default my_session(), request_id text not null, action text not null, asked jsonb not null, print text not null, shows jsonb not null, based_on text not null,
  state text not null default 'waiting' check (state in ('waiting', 'approved', 'declined', 'expired', 'withdrawn')), made_at timestamptz not null default now(), ends_at timestamptz not null default now() + interval '24 hours', decided_by text, decided_at timestamptz, did jsonb,
  primary key (organisation_id, id),
  foreign key (organisation_id, person_id) references member (organisation_id, person_id),
  foreign key (organisation_id, session_id) references session (organisation_id, id),
  foreign key (organisation_id, request_id) references request (organisation_id, id));
create table review_item (
  organisation_id text not null default here(), id text not null, draft_id text not null, artifact_id text not null, place text not null, shown_at text not null, why text not null, main jsonb, proposed jsonb, based_on text not null, choice text, decided_by text, decided_at timestamptz,
  primary key (organisation_id, id), unique (organisation_id, draft_id, artifact_id, place),
  foreign key (organisation_id, draft_id) references draft (organisation_id, id) on delete cascade,
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id));
create table link (
  organisation_id text not null default here(), artifact_id text not null, place text not null, source_id text not null, address text not null, source_place text not null, source_revision bigint not null, mark text not null,
  state text not null default 'current' check (state in ('current', 'changed', 'gone')), checked_to bigint not null,
  primary key (organisation_id, artifact_id, place),
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id) on delete cascade);
create index link_from on link (organisation_id, source_id);
create table search_entry (
  organisation_id text not null default here(), artifact_id text not null, place text not null, shown_at text not null, title text not null, text text not null, role integer not null check (role between 1 and 4), print text not null,
  words tsvector generated always as (setweight(to_tsvector('english', title), 'A') || setweight(to_tsvector('simple', title), 'B') || to_tsvector('english', text) || to_tsvector('simple', text)) stored,
  primary key (organisation_id, artifact_id, place),
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id) on delete cascade);
create index search_words on search_entry using gin (words);
create index search_letters on search_entry using gin ((title || ' ' || text) gin_trgm_ops);
create index title_letters on artifact using gin (title gin_trgm_ops);
create table upload (
  organisation_id text not null default here(), id text not null, person_id text not null default me(), session_id text not null default my_session(), name text not null, size bigint not null, key_print text not null, ends_at timestamptz not null default now() + interval '10 minutes',
  arrived_at timestamptz, path text, type text, primary key (organisation_id, id),
  foreign key (organisation_id, session_id) references session (organisation_id, id));
create table export (
  organisation_id text not null default here(), id text not null, person_id text not null default me(), session_id text not null default my_session(), artifact_id text not null, revision bigint not null, format text not null, copy text not null, role integer not null, name text not null, type text not null, path text not null, size bigint not null,
  key_print text not null, made_at timestamptz not null default now(), ends_at timestamptz not null default now() + interval '10 minutes', used_at timestamptz,
  primary key (organisation_id, id),
  foreign key (organisation_id, session_id) references session (organisation_id, id),
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id) on delete cascade);

do $$ declare t text; begin
  foreach t in array array['request', 'look', 'draft', 'draft_file', 'change', 'snapshot', 'sent', 'approval', 'review_item', 'link', 'search_entry', 'upload', 'export'] loop
    execute format('alter table %I enable row level security', t);
    execute format('create policy own on %I to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()))', t);
  end loop;
end $$;
create policy mine on request as restrictive for insert to office_rows with check (person_id = (select me()) and session_id = (select my_session()));
create policy mine on sent as restrictive to office_rows using (person_id = (select me())) with check (person_id = (select me()));
create policy mine on upload as restrictive to office_rows using (person_id = (select me())) with check (person_id = (select me()) and session_id = (select my_session()));
create policy mine on approval as restrictive to office_rows using (person_id = (select me())) with check (person_id = (select me()));
create policy mine on export as restrictive to office_rows using (person_id = (select me())) with check (person_id = (select me()));
grant select, insert, update on request, draft, approval, upload, export to office_rows;
grant select, insert, delete on look, sent to office_rows;
grant select, insert, update, delete on draft_file, review_item, link, search_entry to office_rows;
grant select, insert, delete on change, snapshot to office_rows;

create policy door on upload for select to office_gate using (true);
create policy door on export for select to office_gate using (true);
grant select on upload, export to office_gate;
grant create on schema door to office_gate;
set role office_gate;
create function door.enter_with(address_key text) returns door.entered language plpgsql security definer set search_path = '' as $$ declare found_one door.entered; its_org text; its_session text; begin
  select x.organisation_id, x.session_id into its_org, its_session from (select organisation_id, session_id from public.upload where key_print = door.print(address_key) and ends_at > now()
    union all select organisation_id, session_id from public.export where key_print = door.print(address_key) and ends_at > now()) x;
  select s.organisation_id, o.name, s.person_id, p.name, p.colour, s.id, s.app, s.app_name, s.kind, s.only_reads, s.resource, m.administrator, (select generation from public.installation), s.ends_at into found_one
    from public.session s join public.member m on m.organisation_id = s.organisation_id and m.person_id = s.person_id join public.organisation o on o.id = s.organisation_id join public.person p on p.id = s.person_id
    where s.organisation_id = its_org and s.id = its_session and s.ended_at is null and s.ends_at > now() and m.left_at is null;
  if not found then raise exception 'no_session'; end if;
  perform door.open(found_one.organisation_id, found_one.person_id, found_one.session_id); return found_one; end $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.enter_with(text) from public;
grant execute on function door.enter_with(text) to office_app;
