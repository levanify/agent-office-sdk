create table search_word (
  organisation_id text not null default here() references organisation (id) on delete cascade, word text not null check (word <> '' and length(word) <= 40), primary key (organisation_id, word));
insert into search_word select distinct organisation_id, m[1] from search_entry, regexp_matches(lower(title || ' ' || text), '[[:alpha:]]{3,40}', 'g') m;
create extension if not exists btree_gin;
create index search_word_letters on search_word using gin (organisation_id, word gin_trgm_ops);
drop index search_words;
create index search_words on search_entry using gin (organisation_id, words);
drop index title_words;
alter table search_word enable row level security;
create policy own on search_word to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()));
grant select, insert on search_word to office_rows;
drop index search_letters;
insert into search_word select distinct organisation_id, m[1] from artifact, regexp_matches(lower(title), '[[:alpha:]]{3,40}', 'g') m on conflict do nothing;
create function learn_entries() returns trigger language plpgsql as $$ begin
  insert into search_word select distinct n.organisation_id, m[1] from new_rows n, regexp_matches(lower(n.title || ' ' || n.text), '[[:alpha:]]{3,40}', 'g') m on conflict do nothing;
  return null; end $$;
create function learn_title() returns trigger language plpgsql as $$ begin
  insert into search_word select distinct new.organisation_id, m[1] from regexp_matches(lower(new.title), '[[:alpha:]]{3,40}', 'g') m on conflict do nothing;
  return null; end $$;
create trigger learn_added after insert on search_entry referencing new table as new_rows for each statement execute function learn_entries();
create trigger learn_changed after update on search_entry referencing new table as new_rows for each statement execute function learn_entries();
create trigger learn_title after insert or update of title on artifact for each row execute function learn_title();
create policy door on search_entry for select to office_gate using (true);
create policy door on search_word for select to office_gate using (true);
grant select on search_entry, search_word to office_gate;
grant create on schema door to office_gate;
set role office_gate;
create function door.places_with(exact tsquery, wide tsquery) returns table (artifact_id text, place text, role integer, size integer, fits numeric) language sql stable security definer set search_path = '' as $$
  select e.artifact_id, e.place, e.role, length(e.text), case when e.words operator(pg_catalog.@@) exact then 1 else 0.9 end from public.search_entry e where e.organisation_id = (door.context())[1] and e.words operator(pg_catalog.@@) wide $$;
create function door.words_like(says text) returns table (found text) language sql stable security definer set search_path = '' as $$
  select w.word from public.search_word w where w.organisation_id = (door.context())[1] and w.word operator(public.%) says and public.similarity(w.word, says) >= 0.4 order by public.similarity(w.word, says) desc, w.word limit 5 $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.places_with(tsquery, tsquery), door.words_like(text) from public;
grant execute on function door.places_with(tsquery, tsquery), door.words_like(text) to office_app, office_work;
