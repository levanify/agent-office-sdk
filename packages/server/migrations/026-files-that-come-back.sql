create table given_copy (
  organisation_id text not null default here(), id text not null, artifact_id text not null, revision bigint not null, copy text not null check (copy in ('full', 'clean', 'numbers')), contents text not null, path text not null, made_at timestamptz not null default now(),
  primary key (organisation_id, id), unique (organisation_id, artifact_id, revision, copy, contents),
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id) on delete cascade);
create index given_path on given_copy (organisation_id, path);
alter table given_copy enable row level security;
create policy own on given_copy to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()));
grant select, insert on given_copy to office_rows;
alter table draft_file add column asks jsonb not null default '[]', add column came_as text;
create index draft_came_as on draft_file (organisation_id, artifact_id, came_as) where came_as is not null;
