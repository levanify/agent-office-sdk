create index job_open on job (organisation_id, due_at) where done_at is null;
create index job_taken on job (organisation_id, taken_until desc nulls last);
grant create on schema door to office_gate;
set role office_gate;
create or replace function door.next_job(kinds text[]) returns table (id text, what text, about text, asked jsonb, claim text, organisation_id text, session_id text) language plpgsql security definer set search_path = '' as $$ declare j record; whose text; its_claim text := door.fresh_id('k_'); begin
  for whose in select o.id from public.organisation o where exists (select from public.job x where x.organisation_id = o.id and x.done_at is null and x.due_at <= now() and (x.taken_until is null or x.taken_until < now()) and x.what = any (kinds) and (x.what = 'look at the organisation' or o.closed_at is null))
    order by (select max(x.taken_until) from public.job x where x.organisation_id = o.id) nulls first, o.id
  loop loop
    select * into j from public.job x where x.organisation_id = whose and x.done_at is null and x.due_at <= now() and (x.taken_until is null or x.taken_until < now()) and x.what = any (kinds)
      and (x.what = 'look at the organisation' or exists (select from public.organisation o where o.id = whose and o.closed_at is null)) order by x.due_at limit 1 for update skip locked;
    exit when not found;
    if j.tries < 5 and (j.session_id is null or door.holds(j.organisation_id, j.session_id) is not null) then
      update public.job x set taken_until = now() + interval '5 minutes', claim = its_claim, tries = x.tries + 1 where x.organisation_id = j.organisation_id and x.id = j.id;
      perform door.open(j.organisation_id, coalesce(door.holds(j.organisation_id, j.session_id), ''), coalesce(j.session_id, ''));
      return query select j.id, j.what, j.about, j.asked, its_claim, j.organisation_id, j.session_id; return;
    end if;
    update public.job x set done_at = now(), dropped = true where x.organisation_id = j.organisation_id and x.id = j.id;
  end loop; end loop;
end $$;
reset role;
revoke create on schema door from office_gate;
