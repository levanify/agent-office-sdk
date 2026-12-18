grant update on client to office_gate;
grant create on schema door to office_gate;
set role office_gate;
create function door.without_port(address text) returns text language sql immutable set search_path = '' as $$ select regexp_replace(address, '^(http://(?:localhost|127\.0\.0\.1|\[::1\])):[0-9]+(?=/|$)', '\1') $$;
create function door.know_client(its_address text, called text, its_redirects text[]) returns void language plpgsql security definer set search_path = '' as $$ begin
  if its_address not like 'https://%' then raise exception 'not_allowed'; end if;
  insert into public.client (id, name, redirects) values (its_address, called, its_redirects) on conflict (id) do update set name = excluded.name, redirects = excluded.redirects, made_at = now(); end $$;
create or replace function door.make_code(arrival_key text, confirmed text, for_client text, its_redirect text, its_challenge text) returns text language plpgsql security definer set search_path = '' as $$ declare which text; key text := door.fresh_key('oc_'); begin
  if (select x.print from door.arrived(arrival_key) x) is distinct from confirmed then raise exception 'changed_since'; end if;
  select a.id into which from public.arrival a where a.key_print = door.print(arrival_key) and a.app = for_client;
  if not found or not exists (select from public.client c, unnest(c.redirects) r where c.id = for_client and door.without_port(r) = door.without_port(its_redirect)) then raise exception 'not_allowed'; end if;
  insert into public.code (print, arrival_id, client_id, redirect, challenge) values (door.print(key), which, for_client, its_redirect, its_challenge); return key; end $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.without_port(text), door.know_client(text, text, text[]) from public;
grant execute on function door.know_client(text, text, text[]) to office_door;
