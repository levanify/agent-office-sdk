alter table export add column pdf_sources jsonb
  check (pdf_sources is null or (jsonb_typeof(pdf_sources) = 'array' and jsonb_array_length(pdf_sources) between 1 and 8));

create function current_pdf_sources(sources jsonb) returns boolean language sql stable as $$
  select sources is null or not exists (
    select from jsonb_to_recordset(sources) as s(id text, revision bigint)
      left join artifact a on a.organisation_id = (select here()) and a.id = s.id
      where a.id is null or a.gone or a.type <> 'pdf' or a.revision is distinct from s.revision or not still_opens(s.id, null, 3)
  )
$$;
