grant create on schema door to office_gate;
set role office_gate;
create function door.first_for_a_while(its_print text, seconds integer) returns boolean language plpgsql security definer set search_path = '' as $$ begin
  delete from public.single_use x where x.print = its_print and x.ends_at <= now();
  insert into public.single_use values (its_print, 'asked', '', now() + make_interval(secs => seconds)) on conflict do nothing; return found; end $$;
create function door.has_account(its_email text) returns boolean language sql stable security definer set search_path = '' as $$
  select exists (select from public.password p join public.identity i on i.issuer = 'local' and i.subject = p.subject join public.member m on m.person_id = i.person_id and m.left_at is null where p.email = lower(its_email)) $$;
create function door.sign_up(its_email text, its_subject text, its_salt text, its_hash text) returns void language plpgsql security definer set search_path = '' as $$ begin
  perform pg_advisory_xact_lock(hashtextextended('account of ' || lower(its_email), 0));
  if door.has_account(its_email) then raise exception 'taken'; end if;
  delete from public.password p where p.email = lower(its_email);
  insert into public.password values (lower(its_email), its_subject, its_salt, its_hash); end $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.first_for_a_while(text, integer), door.has_account(text), door.sign_up(text, text, text, text) from public;
grant execute on function door.first_for_a_while(text, integer), door.has_account(text), door.sign_up(text, text, text, text) to office_door;
