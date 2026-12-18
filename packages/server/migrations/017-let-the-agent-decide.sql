alter table draft add column handed_by text, add column handed_at timestamptz,
  add foreign key (organisation_id, handed_by) references member (organisation_id, person_id),
  add check ((handed_by is null) = (handed_at is null)), add check (handed_by is null or state = 'review');
alter table review_item add column by_agent jsonb, add check (by_agent is null or choice is not null);
alter table change add column decided jsonb;
