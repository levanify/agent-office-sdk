// node experiments/database/run.mjs
// Starts its own empty Postgres in Docker, with no network and nothing kept, and removes it at the end.
import { execFile, execFileSync, spawnSync } from 'node:child_process'
import { readFileSync } from 'node:fs'
const name = `agent-office-throwaway-${process.pid}`, image = 'postgres:16'
let problems = 0
const docker = (args, input) => spawnSync('docker', args, { input, encoding: 'utf8' })
/** Runs SQL as one account, and gives back rows or the reason it was refused. */
function sql(text, user = 'app', db = 'office') { const r = docker(['exec', '-i', name, 'psql', '-U', user, '-d', db, '-AtqX', '-v', 'ON_ERROR_STOP=1'], text); return r.status === 0 ? r.stdout.trim() : `REFUSED ${/ERROR:\s+(.*)/.exec(r.stderr)?.[1] ?? r.stderr}` }
/** Each person signs in once for each organisation. After that the key is all that the server has. */
const keys = {}, key = (who, org) => keys[`${who} ${org}`] ??= sql(`select door.start('google', '${who}', '${org}', 'browser')`)
/** Each transaction starts with a key. The database finds out whose it is. */
const entering = (who, org) => `select door.enter('${key(who, org)}') \\g /dev/null\n`, as = (org, text, who = org === 'acme' ? 'ana' : 'cat') => sql(`begin; ${entering(who, org)}${text}\n; commit;`)
const test = (what, ok, detail = '') => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${what}${ok ? '' : `  ${detail}`}`) }
const refused = (result, why) => result.startsWith('REFUSED') && result.includes(why)
try {
  execFileSync('docker', ['run', '-d', '--rm', '--pull', 'never', '--network', 'none', '--tmpfs', '/var/lib/postgresql/data', '-e', 'POSTGRES_HOST_AUTH_METHOD=trust', '-e', 'POSTGRES_DB=office', '--name', name, image], { stdio: 'ignore' })
  for (let i = 0; i < 100 && sql('select 1', 'postgres') !== '1'; i++) await new Promise((r) => setTimeout(r, 200))
  await new Promise((r) => setTimeout(r, 1200)); for (let i = 0; i < 50 && sql('select 1', 'postgres') !== '1'; i++) await new Promise((r) => setTimeout(r, 200))   // it restarts once while setting up
  const made = sql(readFileSync(new URL('schema.sql', import.meta.url), 'utf8'), 'postgres'); if (made.startsWith('REFUSED')) throw new Error(made)
  sql(`insert into organisation values ('acme', 'Acme'), ('bolt', 'Bolt'); insert into person values ('ana'), ('ben'), ('cat'), ('dan'); insert into identity select 'google', id, id from person;
    insert into member values ('acme', 'ana'), ('acme', 'ben'), ('bolt', 'cat'), ('bolt', 'dan');
    insert into workspace (organisation_id, id) values ('acme', 'w_a'), ('bolt', 'w_b');
    insert into folder (organisation_id, workspace_id, id, name) values ('acme', 'w_a', 'f_a', 'Deals'), ('bolt', 'w_b', 'f_b', 'Deals');
    insert into artifact (organisation_id, workspace_id, id, folder_id, title) values ('acme', 'w_a', 'a_a', 'f_a', 'Acme model'), ('bolt', 'w_b', 'a_b', 'f_b', 'Bolt model');
    insert into access (organisation_id, person_id, workspace_id, role) values ('acme', 'ana', 'w_a', 'owner'), ('acme', 'ben', 'w_a', 'editor'), ('bolt', 'cat', 'w_b', 'owner');
    insert into folder_change values ('acme', 'w_a', 0, 'ana', '[]', '[]'), ('bolt', 'w_b', 0, 'cat', '[]', '[]');
    insert into job (organisation_id, id, person_id, what) values ('acme', 'j_a', 'ana', 'search text'), ('bolt', 'j_b', 'cat', 'search text');`, 'postgres')

  console.log('Organisations')
  const tables = sql(`select table_name from information_schema.columns where column_name = 'organisation_id' and table_schema = 'public' order by 1`, 'postgres').split('\n')
  test(`Code that forgets to say which organisation gets nothing, in all ${tables.length} tables`, [...tables, 'organisation', 'person'].every((t) => sql(`select count(*) from ${t}`) === '0'))
  test('A query without any filter returns one organisation', tables.every((t) => as('acme', `select string_agg(distinct organisation_id, ',') from ${t}`) === 'acme'))
  test('It does not see who the other organisation\'s people are', as('acme', `select string_agg(id, ',' order by id) from person`) === 'ana,ben')
  test('It cannot change or remove the other one\'s rows, even by name', tables.every((t) => [`update ${t} set organisation_id = organisation_id`, `delete from ${t}`].every((what) => { const r = as('acme', `with x as (${what} where organisation_id = 'bolt' returning 1) select count(*) from x`); return r === '0' || ['session', 'job'].includes(t) && refused(r, 'permission denied') })))
  test('It cannot hand a row to the other one', refused(as('acme', `update artifact set organisation_id = 'bolt', workspace_id = 'w_b', folder_id = null where id = 'a_a'`), 'row-level security'))
  test('It cannot add a row there', refused(as('acme', `insert into artifact values ('bolt', 'w_b', 'a_x', null, 'x')`), 'row-level security'))
  test('The next request on the same connection starts with nothing', sql(`begin; ${entering('ana', 'acme')}commit; select count(*) from artifact;`) === '0')
  // Even with that protection off, the references themselves refuse. The database owner is not limited by it.
  test('A file cannot be shared with someone from another organisation', refused(sql(`insert into access (organisation_id, person_id, artifact_id, role) values ('acme', 'cat', 'a_a', 'viewer')`, 'postgres'), 'foreign key'))
  test('A file cannot be put in another organisation\'s folder', refused(sql(`update artifact set folder_id = 'f_b' where id = 'a_a'`, 'postgres'), 'foreign key'))
  const leaves = (org, who) => `update member set left_at = now() where organisation_id = '${org}' and person_id = '${who}'`
  test('Someone who has left cannot enter with the key they had, and history still names them', refused(sql(`begin; ${leaves('acme', 'ben')}; select door.enter('${key('ben', 'acme')}'); rollback`, 'postgres'), 'no_session') && sql(`select count(*) from member where person_id = 'ben'`, 'postgres') === '1')

  console.log('\nThe door: what happens before an organisation is known')
  // Gil works for both. This is where a server that names the organisation itself would go wrong.
  sql(`insert into person values ('gil'); insert into identity values ('google', 'gil', 'gil'); insert into member values ('acme', 'gil'), ('bolt', 'gil')`, 'postgres')
  const sees = (org, who) => as(org, `select string_agg(id, ',') from artifact`, who)
  test('Someone who works for two organisations has a session for each. Each shows one of them', sees('acme', 'gil') === 'a_a' && sees('bolt', 'gil') === 'a_b' && key('gil', 'acme') !== key('gil', 'bolt'))
  test('A session for an organisation where someone does not work cannot be started', refused(sql(`select door.start('google', 'ana', 'bolt', 'browser')`), 'not_a_member') && refused(sql(`select door.start('microsoft', 'ana', 'acme', 'browser')`), 'not_a_member'))
  const another = sql(`select door.start('google', 'gil', 'acme', 'an agent')`), tryKey = (k) => sql(`begin; select door.enter('${k}') \\g /dev/null\nselect count(*) from artifact; commit`)
  sql(`update session set ended_at = now() where app = 'an agent'`, 'postgres'); test('Disconnecting an agent ends its session, and leaves the person signed in', refused(tryKey(another), 'no_session') && sees('acme', 'gil') === 'a_a')
  const old = sql(`select door.start('google', 'gil', 'acme', 'an old one')`); sql(`update session set ends_at = now() where app = 'an old one'`, 'postgres'); test('A session that ran out, and a key that never was one, open nothing', refused(tryKey(old), 'no_session') && refused(tryKey('x'), 'no_session') && refused(tryKey(''), 'no_session'))
  test('The server cannot read what is kept of a key, or make a session by hand', refused(as('acme', 'select key_print from session'), 'permission denied') && refused(as('acme', `insert into session values ('acme', 'ana', 'x', 'y', now())`), 'permission denied'))
  test('The server cannot say that it works for someone', refused(sql(`select door.open('bolt', 'cat', 'x')`), 'permission denied'))
  test('No function can be told who is asking', sql(`select coalesce(string_agg(proname, ', '), '') from pg_proc p where pronamespace = 'public'::regnamespace and proargnames && array['who', 'person', 'person_id', 'org', 'organisation', 'organisation_id', 'asker']`, 'postgres') === '')
  test('Writing the organisation into the setting by hand opens nothing', ['["bolt", "cat", "browser", "x"]', '["bolt", "cat", "browser"]', '["bolt", "cat", "browser", null]'].every((c) => sql(`begin; select set_config('app.context', '${c}', true) \\g /dev/null\nselect count(*) from artifact; commit`) === '0'))
  const change = (k, value) => sql(`begin; ${entering('ana', 'acme')}select set_config('app.context', jsonb_set(current_setting('app.context')::jsonb, '{${k}}', '"${value}"')::text, true) \\g /dev/null\nselect count(*) from artifact; commit`)
  test('The proof for one organisation, person or app does not open another', change(0, 'bolt') === '0' && change(1, 'ben') === '0' && change(2, 'an agent') === '0' && change(2, 'browser') === '1')
  const kept = sql(`begin; ${entering('ana', 'acme')}select current_setting('app.context'); commit`), shows = (c) => `select set_config('app.context', '${c}', false) \\g /dev/null\nselect count(*) from artifact;`
  test('A proof that someone kept opens nothing later, on another connection or on the same one', sql(shows(kept)) === '0' && sql(`begin; ${entering('ana', 'acme')}select current_setting('app.context') as c \\gset\ncommit; select set_config('app.context', :'c', false) \\g /dev/null\nselect count(*) from artifact;`) === '0')
  test('The server cannot make a proof, or read what it is made with', refused(sql(`select door.proof('bolt', 'cat', 'browser')`), 'permission denied') && refused(sql('select * from door.secret'), 'permission denied'))
  const first = sql(`select door.person_for('google', '117', 'p_1')`); test('A first sign-in makes a person. The next one finds the same', first === 'p_1' && sql(`select door.person_for('google', '117', 'p_2')`) === 'p_1')
  test('The same number from another sign-in service is someone else', sql(`select door.person_for('microsoft', '117', 'p_3')`) === 'p_3')
  test('Someone sees their own organisations, and no others', sql(`select string_agg(id, ',') from door.organisations_of('google', 'gil')`) === 'acme,bolt' && sql(`select string_agg(id, ',') from door.organisations_of('google', 'ana')`) === 'acme' && sql(`select count(*) from door.organisations_of('google', '117')`) === '0')
  const worker = (then = `select coalesce(string_agg(distinct organisation_id, ','), 'none') from artifact`) => sql(`begin; select door.next_job(); ${then}; commit`).replace('\n', ' '), jobs = () => sql(`select string_agg(id || case when dropped then ' dropped' when done then ' done' else '' end, ', ' order by id) from job`, 'postgres')
  const work = [1, 2, 3].map(() => worker()); test('A worker gets a job together with its organisation, once each', work.slice(0, 2).sort().join() === 'j_a acme,j_b bolt' && work[2].trim() === 'none', work.join(' | '))
  sql(`delete from job; insert into job (organisation_id, id, person_id, what) values ('acme', 'j_1', 'gil', 'export'), ('acme', 'j_2', null, 'refresh links'); ${leaves('acme', 'gil')}`, 'postgres')
  const after = [worker(), worker()]; test('Gil leaves Acme. Their export is dropped, and the links of the files they changed are still refreshed', after[0] === 'j_2 acme' && after[1].trim() === 'none' && jobs() === 'j_1 dropped, j_2', `${after.join(' | ')} ${jobs()}`)
  sql(`delete from job; insert into job (organisation_id, id, person_id, what) values ('acme', 'j_3', null, 'refresh links')`, 'postgres'); test('Work that belongs to nobody has no role, so it cannot change a folder', refused(worker(`select add_folder('w_a', 'f_x', 'x', null)`), 'not_found'))
  test('Work that somebody asked for cannot pass as work of nobody, or the other way round', refused(sql(`insert into job (organisation_id, id, person_id, what) values ('acme', 'j_4', null, 'export')`, 'postgres'), 'check') && refused(sql(`insert into job (organisation_id, id, person_id, what) values ('acme', 'j_4', 'ana', 'refresh links')`, 'postgres'), 'check'))
  const ask = (who, person, what, id) => as('acme', `insert into job (organisation_id, id, person_id, what) values ('acme', '${id}', ${person}, '${what}')`, who)
  test('Ben can ask for work in his own name or in nobody\'s, and not in Ana\'s', !ask('ben', `'ben'`, 'export', 'j_5').startsWith('REFUSED') && !ask('ben', 'null', 'refresh links', 'j_6').startsWith('REFUSED') && refused(ask('ben', `'ana'`, 'export', 'j_7'), 'row-level security'))
  test('Nor can he pass his work on to Ana, or see what she asked for', refused(as('acme', `update job set person_id = 'ana' where id = 'j_5'`, 'ben'), 'permission denied') && as('acme', `select count(*) from job where id = 'j_5'`, 'ana') === '0' && as('acme', `select count(*) from job where id = 'j_5'`, 'ben') === '1'); sql('delete from job', 'postgres')
  test('The account behind the door cannot open a file or a folder', ['artifact', 'folder', 'access', 'folder_change', 'workspace'].every((t) => refused(sql(`set role door; select * from ${t}`, 'postgres'), 'permission denied')))

  // What the tables and the door look like is written down once. Anything else that the database holds is a finding.
  const ours = `n.nspname !~ '^pg_' and n.nspname <> 'information_schema'`, itsName = `n.nspname || '.' || c.relname`, global = `('public.organisation', 'public.person', 'public.identity', 'door.secret')`, own = 'organisation_id=(selecthere()ashere)', bare = (c) => `regexp_replace(lower(${c}), '[\\s()]', '', 'g')`
  const doors = `('context()', 'enter(key text)', 'next_job()', 'open(org text, who text, app text)', 'organisations_of(from_issuer text, its_subject text)', 'person_for(from_issuer text, its_subject text, new_id text)', 'proof(org text, who text, app text)', 'start(from_issuer text, its_subject text, org text, for_app text)')`
  const may = `('identity SELECT', 'identity INSERT', 'person SELECT', 'person INSERT', 'member SELECT', 'organisation SELECT', 'job SELECT', 'session SELECT', 'session INSERT', 'secret SELECT')`
  const review = `select string_agg(what, '; ') from (
    select 'no protection on ' || c.relname as what from pg_class c join pg_namespace n on n.oid = c.relnamespace where c.relkind in ('r', 'p') and ${ours} and not c.relrowsecurity
    union all select 'no rule on ' || c.relname from pg_class c join pg_namespace n on n.oid = c.relnamespace where c.relkind in ('r', 'p') and ${ours} and ${itsName} not in ('public.identity', 'door.secret') and not exists (select from pg_policy p where p.polrelid = c.oid and p.polroles = array['app'::regrole::oid])
    union all select 'no organisation on ' || c.relname from pg_class c join pg_namespace n on n.oid = c.relnamespace where c.relkind in ('r', 'p') and ${ours} and ${itsName} not in ${global} and not exists (select from pg_attribute a where a.attrelid = c.oid and a.attname = 'organisation_id' and a.attnotnull)
    union all select 'another rule on ' || tablename || ' for ' || array_to_string(roles, ', ') from pg_policies n where n.schemaname !~ '^pg_' and not (
      roles = '{door}' and schemaname || '.' || tablename in ('public.identity', 'public.person', 'public.member', 'public.organisation', 'public.job', 'public.session', 'door.secret')
      or roles = '{app}' and cmd = 'ALL' and ${bare('qual')} = case tablename when 'organisation' then '${own.replace('organisation_id', 'id').replace(/[()]/g, '')}' when 'person' then 'existsselectfrommembermwherem.person_id=person.id' when 'job' then '${own.replace(/[()]/g, '')}andperson_idisnullorperson_id=selectmeasme' else '${own.replace(/[()]/g, '')}' end and (with_check is null or with_check = qual))
    union all select 'a reference without the organisation on ' || conrelid::regclass from pg_constraint k where contype = 'f' and confrelid not in ('organisation'::regclass, 'person'::regclass) and not exists (select from unnest(conkey, confkey) as p(a, b) join pg_attribute x on x.attrelid = conrelid and x.attnum = a join pg_attribute y on y.attrelid = confrelid and y.attnum = b where x.attname = 'organisation_id' and y.attname = 'organisation_id')
    union all select 'an account that ignores the rules' from pg_roles where rolname in ('app', 'door') and (rolsuper or rolbypassrls) union all select 'the server owns ' || relname from pg_class where relowner = 'app'::regrole
    union all select 'the server can become ' || roleid::regrole from pg_auth_members where member = 'app'::regrole
    union all select 'a function that ignores the rules: ' || proname from pg_proc p join pg_namespace n on n.oid = p.pronamespace where prosecdef and ${ours} and not (n.nspname = 'door' and proowner = 'door'::regrole and proconfig::text like '%search_path=%' and proname || '(' || pg_get_function_identity_arguments(p.oid) || ')' in ${doors})
    union all select 'the server may call ' || p.proname from pg_proc p join pg_namespace n on n.oid = p.pronamespace where n.nspname = 'door' and p.proname not in ('enter', 'context', 'person_for', 'organisations_of', 'start', 'next_job') and has_function_privilege('app', p.oid, 'execute')
    union all select 'everybody can ' || lower(privilege_type) || ' ' || table_schema || '.' || table_name from information_schema.role_table_grants where grantee = 'PUBLIC' and table_schema !~ '^pg_' and table_schema <> 'information_schema'
    union all select 'the door can ' || lower(privilege_type) || ' ' || table_name from information_schema.role_table_grants where grantee = 'door' and table_name || ' ' || privilege_type not in ${may}
    union all select 'the door can change ' || column_name || ' of ' || table_name from information_schema.column_privileges where grantee = 'door' and privilege_type = 'UPDATE' and table_name || ' ' || column_name not in ('job taken_until', 'job done', 'job dropped')
    union all select 'the server can ' || lower(privilege_type) || ' ' || table_schema || '.' || table_name from information_schema.role_table_grants where grantee = 'app' and table_schema !~ '^pg_' and table_schema <> 'information_schema' and (privilege_type not in ('SELECT', 'INSERT', 'UPDATE', 'DELETE')
      or table_schema = 'door' or table_schema = 'public' and table_name in ('identity', 'person', 'organisation', 'session', 'job') and table_name || ' ' || privilege_type not in ('person SELECT', 'organisation SELECT', 'job SELECT', 'job INSERT'))
    union all select 'the server can ' || lower(privilege_type) || ' ' || column_name || ' of ' || table_name from information_schema.column_privileges where grantee = 'app' and table_schema = 'public' and (table_name = 'identity' or table_name = 'session' and (privilege_type = 'UPDATE' and column_name <> 'ended_at' or privilege_type = 'INSERT' or column_name = 'key_print') or table_name = 'job' and privilege_type = 'UPDATE' and column_name <> 'done')
    union all select 'a function that is told who is asking: ' || proname from pg_proc p join pg_namespace n on n.oid = p.pronamespace where ${ours} and n.nspname <> 'door' and proargnames && array['who', 'person', 'person_id', 'org', 'organisation', 'organisation_id', 'asker']
    union all select 'a view that ignores the rules: ' || relname from pg_class c join pg_namespace n on n.oid = c.relnamespace where relkind in ('v', 'm') and ${ours} and not coalesce(reloptions::text like '%security_invoker=true%', false)) found`
  test('A script finds nothing wrong in the tables', sql(review, 'postgres') === '', sql(review, 'postgres'))
  const slips = { 'a table without protection': `create table note (organisation_id text not null, body text)`, 'a table without an organisation': `create table cache (id text, body text)`, 'a rule that lets everything through': `create policy all_of_it on artifact to app using (true)`,
    'a rule that hides rows and still lets anyone add them': `drop policy own on artifact; create policy own on artifact to app using (organisation_id = (select here())) with check (true)`, 'a second rule, only for adding': `create policy more on artifact for insert to app with check (true)`, 'a looser rule for people': `drop policy own on person; create policy own on person to app using (true)`,
    'protection switched on with no rule': `create table note (organisation_id text not null); alter table note enable row level security`, 'a table in a corner of its own': `create schema extra; create table extra.note (organisation_id text not null, body text)`, 'a rule for everybody': `create policy own2 on artifact using (organisation_id = (select here()))`,
    'a reference without the organisation': `create unique index u on folder (id); create table tag (organisation_id text not null, folder_id text references folder (id)); alter table tag enable row level security`, 'an account above the rules': `alter role app bypassrls`, 'a server that can become the door': `grant door to app`,
    'a view, which runs as its owner': `create view titles as select title from artifact`, 'a function that runs as its owner': `create function peek() returns bigint language sql security definer as 'select count(*) from artifact'`, 'another function at the door': `set role door; create function door.peek() returns bigint language sql security definer set search_path = '' as 'select count(*) from public.member'; reset role`,
    'a door that can read files': `grant select on artifact to door`, 'a server that can make its own proof': `grant execute on all functions in schema door to app`, 'a proof that anyone can make': `grant execute on function door.proof to public`,
    'a server that can read what is kept of a key': `grant select on session to app`, 'a function that is told who is asking': `create function show_all(who text) returns bigint language sql as 'select count(*) from artifact'`,
    'a server that can start a session for anyone': `grant insert on session to app`, 'a server that can hand a session to somebody else': `grant update (person_id) on session to app`, 'a server that can empty a table, which no rule stops': `grant truncate on artifact to app`, 'a server that can give its work to somebody else': `grant update on job to app`,
    'work that anyone can ask for in another name': `drop policy own on job; create policy own on job to app using (organisation_id = (select here()))`, 'a table open to every account': `grant select on artifact to public`, 'a table without an organisation, under a name that is allowed elsewhere': `create schema extra; create table extra.identity (subject text, body text); alter table extra.identity enable row level security`,
    'a second table of secrets': `create schema extra; create table extra.secret (value text); alter table extra.secret enable row level security` }
  for (const [slip, text] of Object.entries(slips)) { const said = sql(`begin; ${text}; ${review}; rollback`, 'postgres'); test(`The script notices ${slip}: ${said}`, said !== '' && !said.startsWith('REFUSED'), said) }

  console.log('\nWhich tables a query uses, asked from the database itself')
  /** Every query of the product stands in a list, so this runs once for each. Nothing is carried out: the database only says how it would do it. */
  const tablesOf = (query) => { const said = sql(`explain (generic_plan, format json) ${query}`, 'postgres'); if (said.startsWith('REFUSED')) return said
    const found = new Set(), walk = (n) => { if (n === null || typeof n !== 'object') return; if (n['Relation Name']) found.add(n['Relation Name']); Object.values(n).forEach(walk) }; walk(JSON.parse(said)); return [...found].sort().join() }
  const queries = { 'select person_id from access where artifact_id = $1': 'access', 'select * from public.artifact': 'artifact', 'SELECT * FROM "artifact"': 'artifact', 'with mine as (select id from artifact) select * from access join mine on mine.id = artifact_id': 'access,artifact', 'with mine as (select * from access) select * from mine for update skip locked': 'access',
    'select extract(year from left_at) from member where left_at is distinct from $1': 'member', 'insert into person values ($1) on conflict (id) do update set id = excluded.id': 'person', 'update artifact set folder_id = null from folder where folder.gone': 'artifact,folder', 'delete from access using artifact a where a.id = artifact_id and a.gone': 'access,artifact',
    'select * from unnest($1::text[]) x join access g on g.artifact_id = x': 'access', 'select (select count(*) from artifact a where a.id = g.artifact_id) from access g': 'access,artifact', 'select * from artifact where id in (select artifact_id from access where role = $1)': 'access,artifact' }
  const misread = Object.entries(queries).filter(([query, tables]) => tablesOf(query) !== tables); test(`${Object.keys(queries).length} queries in every form we could think of: each names exactly its tables`, !misread.length, misread.map(([query, tables]) => `${query}: ${tablesOf(query)}, not ${tables}`).join('; '))
  test('A query with a spelling mistake is found here too', tablesOf('select * from artefact').startsWith('REFUSED'))

  console.log('\nSharing between organisations, added later')
  sql(`create table offered (organisation_id text not null, artifact_id text not null, to_organisation text not null, to_person text not null, role text not null, ends timestamptz not null, primary key (organisation_id, artifact_id, to_organisation, to_person), foreign key (organisation_id, artifact_id) references artifact (organisation_id, id));
    create table accepted (organisation_id text not null, person_id text not null, from_organisation text not null, artifact_id text not null, primary key (organisation_id, person_id, from_organisation, artifact_id), foreign key (organisation_id, person_id) references member (organisation_id, person_id) );
    alter table offered enable row level security; create policy own on offered to app using (organisation_id = (select here())); alter table accepted enable row level security; create policy own on accepted to app using (organisation_id = (select here())); grant select, insert, update, delete on offered, accepted to app;`, 'postgres')
  test('Two new tables are enough. The script still finds nothing wrong', sql(review, 'postgres') === '', sql(review, 'postgres'))
  /** Cat, in Bolt, opens one file of Acme. Each side is asked separately, as itself. */
  const outside = (person, file) => as('bolt', `select from_organisation from accepted where person_id = '${person}' and artifact_id = '${file}'`) === 'acme' ? as('acme', `select a.title from offered o join artifact a on a.id = o.artifact_id where o.artifact_id = '${file}' and to_organisation = 'bolt' and to_person = '${person}' and ends > now()`) : ''
  as('acme', `select add_file('w_a', 'a_other', 'f_a')`)
  test('Nothing is open before either side acts', outside('cat', 'a_a') === '')
  as('bolt', `insert into accepted values ('bolt', 'cat', 'acme', 'a_a')`); test('Accepting without an offer opens nothing', outside('cat', 'a_a') === '')
  as('bolt', `delete from accepted`); as('acme', `insert into offered values ('acme', 'a_a', 'bolt', 'cat', 'viewer', now() + interval '30 days')`); test('An offer that nobody accepted opens nothing', outside('cat', 'a_a') === '')
  as('bolt', `insert into accepted values ('bolt', 'cat', 'acme', 'a_a')`); test('With both, that person opens that file', outside('cat', 'a_a') === 'Acme model')
  test('Not another file, and not for a colleague', outside('cat', 'a_other') === '' && outside('dan', 'a_a') === '')
  test('Searching and listing still show only their own organisation', as('bolt', `select string_agg(id, ',') from artifact`) === 'a_b')
  as('acme', `update offered set ends = now()`); test('When the offer ends, so does the access', outside('cat', 'a_a') === '')

  console.log('\nFolders as tables')
  const a = (text, who) => as('acme', text, who), make = (id, called, into) => a(`select add_folder('w_a', '${id}', '${called}', ${into ? `'${into}'` : 'null'})`), move = (ids, into, who = 'ana', base = '9e15') => a(`select move_items('w_a', array[${ids.map((i) => `'${i}'`)}], ${into ? `'${into}'` : 'null'}, ${base}::bigint)`, who), where = (id) => a(`select coalesce("in", 'top') || case when gone then ' gone' else '' end from items_now('w_a', array['${id}'])`), undo = (r, who = 'ana') => a(`select undo_change('w_a', ${r})`, who)
  const show = () => a(`select md5(string_agg(x::text, ' ' order by x::text)) from (select id, parent_id, name, gone from folder where not gone union all select id, folder_id, title, gone from artifact) x`)
  make('f_1', 'Acme', 'f_a'); make('f_2', 'Models', 'f_1')
  test('The same name in one place is refused, whatever the case of its letters', refused(make('f_x', 'DEALS'), 'one_name'))
  test('The same name written with another accent code is refused', (make('f_c', 'Caf\u00e9'), refused(make('f_x', 'Cafe\u0301'), 'one_name')))
  test('A folder cannot go inside itself, or inside one that it contains', refused(move(['f_a'], 'f_a'), 'inside_itself') && refused(move(['f_a'], 'f_2'), 'inside_itself'))
  const start = show(); test('If one of several items cannot move, none does', refused(move(['a_a', 'f_a'], 'f_2'), 'inside_itself') && show() === start)
  test('An item named twice is refused', refused(move(['a_a', 'a_a', 'f_2'], 'f_c'), 'twice') && show() === start)
  const pair = move(['f_1', 'f_2'], 'f_c'); test('A folder and one inside it can move together', where('f_1') === 'f_c' && where('f_2') === 'f_c'); const back = undo(pair); test('Undoing an undo works too', show() === start && !undo(back).startsWith('REFUSED') && where('f_1') === 'f_c'); undo(Number(back) + 1)
  test('A folder with something in it is not removed', refused(a(`select remove_empty_folder('w_a', 'f_1', 9e15::bigint)`), 'not_empty'))
  const seen = a(`select revision from workspace`); move(['a_a'], 'f_c', 'ben'); test('A move based on an old view is refused', refused(move(['a_a'], 'f_2', 'ana', seen), 'changed_since'))
  // A file that Ben cannot see, in a folder that looks empty to him
  make('f_h', 'Looks empty', 'f_1'); a(`select add_file('w_a', 'a_hidden', 'f_h')`); a(`update artifact set restricted = true where id = 'a_hidden'; insert into access (organisation_id, person_id, artifact_id, role) values ('acme', 'ana', 'a_hidden', 'owner')`)
  const gone = a(`select remove_empty_folder('w_a', 'f_h', 9e15::bigint)`, 'ben')
  test('Removing a folder with a hidden file works, and the file moves up', !gone.startsWith('REFUSED') && where('a_hidden') === 'f_1' && where('f_h') === 'f_1 gone')
  test('His history does not name the file. Its owner\'s does', a(`select count(*) from history_for('w_a') where id = 'a_hidden'`, 'ben') === '0' && a(`select count(*) from history_for('w_a') where id = 'a_hidden' and revision = ${gone}`) === '1')
  test('Moving it by its ID gives the same reply as one that does not exist', move(['a_hidden'], null, 'ben') === move(['a_nothing'], null, 'ben'))
  test('His undo brings back the folder and the file', !undo(gone, 'ben').startsWith('REFUSED') && where('a_hidden') === 'f_h')
  const again = a(`select remove_empty_folder('w_a', 'f_h', 9e15::bigint)`, 'ben'); move(['a_hidden'], 'f_c'); test('If its owner has moved the file since, his undo leaves it there and says nothing', !undo(again, 'ben').startsWith('REFUSED') && where('a_hidden') === 'f_c' && where('f_h') === 'f_1')
  // Ben knows the number of a change, and not what was in it
  make('f_p', 'Private work', 'f_1'); a(`select add_file('w_a', 'a_secret', 'f_1'); update artifact set restricted = true where id = 'a_secret'; insert into access (organisation_id, person_id, artifact_id, role) values ('acme', 'ana', 'a_secret', 'owner')`)
  const born = Number(a(`select revision from workspace where id = 'w_a'`)), unborn = undo(born, 'ben'); test('He cannot undo the making of a file that he cannot see, and the reply does not name it', refused(unborn, 'not_found') && !unborn.includes('a_secret') && where('a_secret') === 'f_1', unborn)
  const apart = move(['a_secret'], 'f_p'), lone = undo(apart, 'ben'); test('He cannot undo its move either', refused(lone, 'not_found') && where('a_secret') === 'f_p', `${lone} ${where('a_secret')}`)
  move(['a_secret'], 'f_1'); a(`select add_file('w_a', 'a_open', 'f_1')`); const both = move(['a_secret', 'a_open'], 'f_p'); undo(both, 'ben'); test('If a change moved one that he can see as well, only that one goes back', where('a_open') === 'f_1' && where('a_secret') === 'f_p', `${where('a_open')} ${where('a_secret')}`)
  // A whole tree, with a file that Ben cannot see two levels down
  make('f_t', 'Tree', 'f_a'); make('f_u', 'Under', 'f_t'); make('f_v', 'Under that', 'f_u')
  a(`select add_file('w_a', 'a_bens', 'f_t')`, 'ben'); a(`select add_file('w_a', 'a_deep', 'f_v'); select add_file('w_a', 'a_top', 'f_t'); update artifact set restricted = true where id in ('a_deep', 'a_top'); insert into access (organisation_id, person_id, artifact_id, role) values ('acme', 'ben', 'a_bens', 'owner'), ('acme', 'ana', 'a_deep', 'owner'), ('acme', 'ana', 'a_top', 'owner')`)
  const tree1 = show(), cut = a(`select bin_folder('w_a', 'f_t', in_folder('w_a', 'f_t'))`, 'ben')
  test('Deleting a tree keeps what he cannot see, and moves it to the nearest folder that stays', !cut.startsWith('REFUSED') && where('a_bens') === 'f_v gone'.replace('f_v', 'f_t') && where('a_deep') === 'f_a' && where('a_top') === 'f_a', `${cut} ${where('a_deep')} ${where('a_top')}`)
  test('When the tree comes back, so do they', !a(`select restore_folder('w_a', ${cut}, 'f_t')`, 'ben').startsWith('REFUSED') && show() === tree1)
  const cut2 = a(`select bin_folder('w_a', 'f_t', in_folder('w_a', 'f_t'))`, 'ben'); move(['a_deep'], 'f_c'); const came = a(`select restore_folder('w_a', ${cut2}, 'f_t')`, 'ben')
  test('A file that its owner has moved since stays there, and nothing says so', !came.startsWith('REFUSED') && where('a_deep') === 'f_c' && where('a_top') === 'f_t', came); move(['a_deep'], 'f_v')
  a(`select add_folder('w_a', 'f_z', 'At the top', null)`, 'ben'); a(`select add_file('w_a', 'a_high', 'f_z'); update artifact set restricted = true where id = 'a_high'; insert into access (organisation_id, person_id, artifact_id, role) values ('acme', 'ana', 'a_high', 'owner')`)
  test('From a folder at the top, it moves to the top of the workspace', !a(`select bin_folder('w_a', 'f_z', in_folder('w_a', 'f_z'))`, 'ben').startsWith('REFUSED') && where('a_high') === 'top')
  a(`select add_file('w_a', 'a_seen', 'f_u'); insert into access (organisation_id, person_id, artifact_id, role) values ('acme', 'ana', 'a_seen', 'owner')`); const whole = show(), no = a(`select bin_folder('w_a', 'f_t', in_folder('w_a', 'f_t'))`, 'ben')
  test('A file that he can see and does not own stops the whole deletion', refused(no, 'not_owner') && no.includes('a_seen') && !/a_deep|a_top/.test(no) && show() === whole, no)
  a(`select bin_folder('w_a', 'f_u', in_folder('w_a', 'f_u'))`); const onlyFile = a(`select revision from workspace where id = 'w_a'`), backAgain = a(`select restore_folder('w_a', ${onlyFile}, 'f_u')`, 'ben')
  test('Undoing that would delete someone else\'s file is refused', refused(undo(backAgain, 'ben'), 'not_owner') && !/a_deep|a_top/.test(undo(backAgain, 'ben')))
  const shown = a(`select in_folder('w_a', 'f_t')`); a(`select add_file('w_a', 'a_late', 'f_u')`)
  test('A file added after someone approved the deletion is not deleted with it', refused(a(`select bin_folder('w_a', 'f_t', '${shown}')`), 'changed_since') && where('a_late') === 'f_u')
  const edited = a(`select in_folder('w_a', 'f_t')`); a(`update artifact set revision = revision + 1 where id = 'a_late'`); test('If a file in it was edited after the approval, nothing is deleted either', refused(a(`select bin_folder('w_a', 'f_t', '${edited}')`), 'changed_since'))
  const renamed = a(`select in_folder('w_a', 'f_t')`); a(`select rename_folder('w_a', 'f_v', 'Under that one', 9e15::bigint)`); test('The same if a folder in it got another name', refused(a(`select bin_folder('w_a', 'f_t', '${renamed}')`), 'changed_since'))
  test('The ID of a file is not taken for a folder', [`select remove_empty_folder('w_a', 'a_late', 9e15::bigint)`, `select rename_folder('w_a', 'a_late', 'x', 9e15::bigint)`, `select bin_folder('w_a', 'a_late', array['a_late'])`].every((t) => a(t).startsWith('REFUSED')) && where('a_late') === 'f_u')
  sql(`delete from access where artifact_id = 'a_late'; delete from artifact where id = 'a_late'`, 'postgres'); test('A file that is gone for good is named in nobody\'s history', a(`select count(*) from history_for('w_a') where id = 'a_late'`, 'ben') === '0')
  // Ben's role is taken away while his move waits for its turn
  const slow = new Promise((done) => execFile('docker', ['exec', name, 'psql', '-U', 'postgres', '-d', 'office', '-AtqXc', `begin; select from workspace where id = 'w_a' for update; delete from access where workspace_id = 'w_a' and person_id = 'ben'; select pg_sleep(1.5); commit`], done)); await new Promise((go) => setTimeout(go, 600))
  const before = show(), late = move(['f_c'], 'f_1', 'ben'); await slow; test('Someone who loses the role while waiting in the queue is refused when the turn comes', refused(late, 'not_found') && show() === before, late)
  sql(`insert into access (organisation_id, person_id, workspace_id, role) values ('acme', 'ben', 'w_a', 'editor')`, 'postgres')
  // Who may change folders
  sql(`insert into person values ('eve'), ('fay'); insert into identity values ('google', 'eve', 'eve'), ('google', 'fay', 'fay'); insert into member values ('acme', 'eve'), ('acme', 'fay'); insert into access (organisation_id, person_id, workspace_id, role) values ('acme', 'eve', 'w_a', 'viewer')`, 'postgres')
  const tries = (who) => [`select add_folder('w_a', 'f_eve', 'Mine', null)`, `select rename_folder('w_a', 'f_c', 'Mine', 9e15::bigint)`, `select move_items('w_a', array['f_c'], 'f_1', 9e15::bigint)`, `select remove_empty_folder('w_a', 'f_c', 9e15::bigint)`, `select bin_folder('w_a', 'f_c', array['f_c'])`, `select add_file('w_a', 'a_eve', null)`].map((t) => a(t, who))
  test('Someone who may only view cannot change any of it', tries('eve').every((r) => refused(r, 'not_allowed')), tries('eve').join(' '))
  test('Someone without the workspace is told that it does not exist', tries('fay').every((r) => refused(r, 'not_found')), tries('fay').join(' '))
  const same = show(); test('An ID that is taken never replaces a folder, here or in another workspace', refused(make('f_a', 'Mine', null), 'changed_since') && show() === same && (sql(`insert into workspace (organisation_id, id) values ('acme', 'w_c'); insert into access (organisation_id, person_id, workspace_id, role) values ('acme', 'ana', 'w_c', 'editor')`, 'postgres'), a(`select add_folder('w_c', 'f_a', 'Mine', null)`).startsWith('REFUSED')) && show() === same)
  const acc = a(`select bin_folder('w_a', 'f_c', in_folder('w_a', 'f_c'))`); make('f_acc', 'Cafe\u0301', null); a(`select restore_folder('w_a', ${acc}, 'f_c')`); test('A name taken with another accent code counts as taken when a folder comes back', a(`select name from folder where id = 'f_c'`).endsWith('(2)'), a(`select name from folder where id = 'f_c'`))
  const full = show(), bin = a(`select bin_folder('w_a', 'f_1', in_folder('w_a', 'f_1'))`); test('A deleted folder takes everything with it', where('f_2').endsWith('gone') && where('f_h').endsWith('gone'))
  test('It comes back with everything in it', !a(`select restore_folder('w_a', ${bin}, 'f_1')`).startsWith('REFUSED') && show() === full)
  const bin2 = a(`select bin_folder('w_a', 'f_1', in_folder('w_a', 'f_1'))`); make('f_new', 'Acme', 'f_a'); a(`select restore_folder('w_a', ${bin2}, 'f_1')`); test('If its name is taken, it comes back as "Acme (2)"', a(`select name from folder where id = 'f_1'`) === 'Acme (2)')
  let at = null, levels = 0; while (levels < 20 && !make(`f_d${levels}`, 'x', at).startsWith('REFUSED')) at = `f_d${levels++}`; test('Folders stop at 10 levels', levels === 10)

  // Many people at once, on separate connections, each doing random things to one workspace. A number of steps, and not of seconds, so a slow computer only takes longer.
  sql(`insert into workspace (organisation_id, id) values ('acme', 'w_many'); insert into access (organisation_id, person_id, workspace_id, role) values ('acme', 'ana', 'w_many', 'owner');
    insert into artifact (organisation_id, workspace_id, id, title) select 'acme', 'w_many', 'm_' || i, i from generate_series(1, 200) i; create table tally (organisation_id text, what text); grant insert, select on tally to app; create sequence ids; grant usage on ids to app;
    create function step() returns void language plpgsql as $$ declare k int := floor(random() * 12); f text; g text; m text; r bigint; n text := 'f_m' || nextval('ids'); done text; begin
      perform door.enter('${key('ana', 'acme')}');
      select id into f from folder where workspace_id = 'w_many' and not gone order by random() limit 1; select id into g from folder where workspace_id = 'w_many' order by random() limit 1; m := 'm_' || (1 + floor(random() * 200));
      begin
        if k < 4 then done := 'added'; perform add_folder('w_many', n, chr(97 + floor(random() * 20)::int), case when random() < 0.3 then null else f end);
        elsif k < 8 then done := 'moved'; perform move_items('w_many', array_remove(array[m, g], null), f, 9e15::bigint);
        elsif k < 9 then done := 'renamed'; perform rename_folder('w_many', f, chr(97 + floor(random() * 20)::int), 9e15::bigint);
        elsif k < 10 then done := 'removed'; perform remove_empty_folder('w_many', g, 9e15::bigint);
        elsif k < 11 then done := 'undone'; select revision - floor(random() * 5) into r from workspace where id = 'w_many'; perform undo_change('w_many', r);
        else done := 'file made'; perform add_file('w_many', 'm_' || n, g); end if;
      exception when raise_exception or unique_violation or foreign_key_violation or check_violation or not_null_violation or null_value_not_allowed then done := 'refused'; end;
      insert into tally values ('acme', done); end $$;`, 'postgres')
  docker(['exec', '-i', name, 'sh', '-c', 'cat > /tmp/step.sql'], 'select step();\n')
  const many = docker(['exec', name, 'pgbench', '-U', 'app', '-n', '-c', '12', '-j', '4', '-t', '150', '-f', '/tmp/step.sql', 'office'])
  const tally = Object.fromEntries(sql(`select what, count(*) from tally group by 1 order by 1`, 'postgres').split('\n').map((l) => l.split('|')))
  test(`12 people at once, 150 steps each: ${Object.entries(tally).map(([k, n]) => `${n} ${k}`).join(', ')}`, many.status === 0 && Number(tally.moved) > 100 && Number(tally.undone) > 20 && Number(tally.removed) > 10, many.stderr.slice(-300))
  // Undoing the making of a file puts that file in the bin. Nothing else may.
  test('No file was lost', sql(`select (select count(*) from artifact where workspace_id = 'w_many') = 200 + (select count(*) from tally where what = 'file made') and not exists (select from artifact a where workspace_id = 'w_many' and gone and not exists (select from folder_change c, jsonb_array_elements(c.before) b where c.workspace_id = 'w_many' and c.revision = a.moved_in and b ->> 'id' = a.id and b ->> 'gone' = 'false'))
    and not exists (select from artifact a where workspace_id = 'w_many' and gone and id ~ '^m_[0-9]+$')`, 'postgres') === 't')
  test('Every file and folder can be reached from the top, so no folder is inside itself or in one that is gone', sql(`with recursive down as (select id from folder where workspace_id = 'w_many' and parent_id is null and not gone union select f.id from folder f join down on f.parent_id = down.id where not f.gone)
    select (select count(*) from down) = (select count(*) from folder where workspace_id = 'w_many' and not gone) and not exists (select from artifact where workspace_id = 'w_many' and folder_id is not null and folder_id not in (select id from down))`, 'postgres') === 't')
  test('Each change has its own number, with no gaps', sql(`select count(*) = max(revision) from folder_change where workspace_id = 'w_many'`, 'postgres') === 't')

  console.log('\nSpeed, with 50,000 files in 500 folders, for someone who may not see 1 in 50')
  sql(`insert into workspace (organisation_id, id) values ('acme', 'w_big'); insert into access (organisation_id, person_id, workspace_id, role) values ('acme', 'ben', 'w_big', 'editor');
    insert into folder (organisation_id, workspace_id, id, parent_id, name) select 'acme', 'w_big', 'b_' || i, case when i > 20 then 'b_' || (1 + i % 20) end, 'n' || i from generate_series(1, 500) i;
    insert into artifact (organisation_id, workspace_id, id, folder_id, title, restricted) select 'acme', 'w_big', 'big_' || i, 'b_' || (1 + i % 500), 'File ' || i, i % 50 = 0 from generate_series(1, 50000) i; analyze;`, 'postgres')
  const time = (text) => Math.max(...Array.from({ length: 5 }, () => Number(/Time: ([\d.]+) ms/.exec(as('acme', `\\timing on\n${text};\n\\timing off`, 'ben'))?.[1] ?? NaN)))
  const list = `select count(*) from (select a.id, a.title from artifact a where workspace_id = 'w_big' and folder_id = 'b_7' and not gone and exists (select from access g where g.person_id = 'ben' and (g.artifact_id = a.id or (not a.restricted and g.workspace_id = a.workspace_id))) order by title) x`   // the permission is part of the query, not a question for each row
  const tree = `select count(*) from (select f.id, f.name, f.parent_id from folder f where workspace_id = 'w_big' and not gone) x`
  const speeds = { 'open one folder': time(list), 'read all 500 folders': time(tree), 'move a folder': time(`select move_items('w_big', array['b_' || (100 + floor(random() * 300))::int], 'b_3', 9e15::bigint)`), 'move 100 files': time(`select move_items('w_big', (select array_agg(id) from (select a.id from artifact a where workspace_id = 'w_big' and not restricted order by random() limit 100) x), 'b_4', 9e15::bigint)`) }
  for (const [what, ms] of Object.entries(speeds)) test(`${what}: ${ms.toFixed(0)} ms, the slowest of 5`, ms < 100)
} finally { docker(['rm', '-f', name]) }
console.log(`\n${problems} problems`); process.exitCode = problems ? 1 : 0
