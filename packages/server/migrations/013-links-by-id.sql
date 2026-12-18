alter table link rename column place to link_id;
update link set link_id = substring(link_id from '[^/]+$') where link_id ~ '/l_[^/]+$';
