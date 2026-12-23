create table sheet_filter_view (
  organisation_id text not null default here(),
  person_id text not null default me(),
  artifact_id text not null,
  state jsonb not null,
  primary key (organisation_id, person_id, artifact_id),
  foreign key (organisation_id, person_id) references member (organisation_id, person_id) on delete cascade,
  foreign key (organisation_id, artifact_id) references artifact (organisation_id, id) on delete cascade
);
create index sheet_filter_view_by_file on sheet_filter_view (organisation_id, artifact_id);
alter table sheet_filter_view enable row level security;
create policy own on sheet_filter_view to office_rows using (organisation_id = (select here()) and person_id = (select me())) with check (organisation_id = (select here()) and person_id = (select me()));
grant select, insert, update (state) on sheet_filter_view to office_rows;
