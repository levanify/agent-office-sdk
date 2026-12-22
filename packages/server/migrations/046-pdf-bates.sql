create table pdf_bates (
  organisation_id text not null default here(),
  artifact_id text not null,
  label text not null check (label ~ '^[A-Za-z0-9._-]{0,32}[0-9]$'),
  primary key (organisation_id, label),
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id) on delete cascade
);
create index pdf_bates_by_file on pdf_bates (organisation_id, artifact_id);
alter table pdf_bates enable row level security;
create policy own on pdf_bates to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()));
grant select (organisation_id, artifact_id), insert, delete on pdf_bates to office_rows;
