create table source_file (
  organisation_id text not null default here(), id text not null, name text not null, type text not null, size bigint not null, pages integer, path text not null, added_by text not null default me(), added_at timestamptz not null default now(),
  primary key (organisation_id, id),
  foreign key (organisation_id, added_by) references member (organisation_id, person_id));
create table source_use (
  organisation_id text not null default here(), source_id text not null, artifact_id text not null,
  primary key (organisation_id, source_id, artifact_id),
  foreign key (organisation_id, source_id) references source_file (organisation_id, id),
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id) on delete cascade);
create index source_used_in on source_use (organisation_id, artifact_id);
alter table source_file enable row level security;
alter table source_use enable row level security;
create policy own on source_file to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()));
create policy own on source_use to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()));
grant select, insert on source_file, source_use to office_rows;
grant delete on source_use to office_rows;
grant delete on source_file to office_work;
