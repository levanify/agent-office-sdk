alter table change add column edited boolean not null default true;
update change set edited = false where via = 'system';
