alter table search_entry drop column words;
alter table search_entry add column words tsvector generated always as (
  setweight(to_tsvector('english', translate(title, '/_-–—&', '      ')), 'A') || setweight(to_tsvector('simple', translate(title, '/_-–—&', '      ')), 'A')
  || to_tsvector('english', translate(text, '/_-–—&', '      ')) || to_tsvector('simple', translate(text, '/_-–—&', '      '))) stored;
create index search_words on search_entry using gin (words);
alter table artifact add column title_words tsvector generated always as (to_tsvector('english', translate(title, '/_-–—&.', '       ')) || to_tsvector('simple', translate(title, '/_-–—&.', '       '))) stored;
create index title_words on artifact using gin (title_words);
