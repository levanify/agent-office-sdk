drop policy own on sheet_filter_view;
create policy own on sheet_filter_view to office_rows using (organisation_id = (select here())) with check (organisation_id = (select here()));
create policy mine on sheet_filter_view as restrictive to office_app using (person_id = (select me())) with check (person_id = (select me()));
