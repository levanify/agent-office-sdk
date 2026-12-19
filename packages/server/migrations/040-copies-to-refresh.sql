alter table given_copy drop constraint given_copy_copy_check;
alter table given_copy add constraint given_copy_copy_check check (copy in ('full', 'clean', 'numbers', 'refresh'));
