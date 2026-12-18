alter table review_item drop column main, drop column proposed, add column shown jsonb not null default '{"choices": ["main", "draft"]}';
alter table artifact add column original_name text;
create or replace function hold(w text) returns bigint language plpgsql as $$ declare r bigint; its_role integer; begin
  for turn in 1 .. 2 loop
    its_role := role_in(w); if its_role is null then raise exception 'not_found'; end if;
    if its_role < 3 then raise exception 'not_allowed'; end if;
    if turn = 1 then select revision into r from workspace where id = w for no key update; end if; end loop; return r; end $$;
