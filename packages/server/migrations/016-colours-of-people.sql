grant create on schema door to office_gate;
set role office_gate;
create function door.colour_of(who text) returns text language sql immutable set search_path = '' as $$
  select (array['#B45309', '#047857', '#7C3AED', '#BE123C', '#0E7490', '#A21CAF', '#4D7C0F', '#C2410C', '#4338CA', '#0F766E', '#9D174D', '#64748B'])[1 + abs(hashtext(who)::bigint) % 12] $$;
create or replace function door.arrive(from_issuer text, its_subject text, its_email text, checked boolean, its_name text, for_app text, for_app_name text) returns text language plpgsql security definer set search_path = '' as $$
declare who text; key text := door.fresh_key('ar_'); begin
  select person_id into who from public.identity where issuer = from_issuer and subject = its_subject;
  if not found then
    who := door.fresh_id('u_');
    insert into public.person values (who, its_name, its_email, door.colour_of(who));
    insert into public.identity (issuer, subject, person_id, email) values (from_issuer, its_subject, who, its_email);
  elsif checked and its_email <> '' then
    update public.identity i set email = its_email where i.issuer = from_issuer and i.subject = its_subject and lower(i.email) <> lower(its_email);
    if found then update public.person p set email = its_email where p.id = who; end if;
  end if;
  insert into public.arrival (id, key_print, person_id, email, email_checked, app, app_name, kind, only_reads) values (door.fresh_id('r_'), door.print(key), who, lower(its_email), checked, for_app, for_app_name, 'web', false);
  return key; end $$;
reset role;
revoke create on schema door from office_gate;
revoke all on function door.colour_of(text) from public;
grant execute on function door.colour_of(text) to current_user;
update person set colour = door.colour_of(id);
