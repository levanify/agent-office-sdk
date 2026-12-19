alter table artifact add column signature text not null default 'none' check (signature in ('none', 'holds', 'ended'));
