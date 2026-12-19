alter table change add column went bytea;
create index change_went on change (organisation_id, artifact_id, branch, revision) where went is not null;
