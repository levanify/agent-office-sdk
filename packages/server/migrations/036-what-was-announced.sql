create table announced (name text primary key, announced_on text not null, kept_at timestamptz not null default now());
alter table announced enable row level security;
