// node experiments/database/undo.mjs
// An agent works on one request for minutes, in several files and many calls. Can all of it be undone, everywhere or nowhere, while others keep editing?
// A request is a row of its own. Every change belongs to one. Undoing closes it first and saves that, so nothing of it can arrive later and the list of its files is final.
// Then the server of each file holds that file. Only when all of them do is anything changed.
import { execFile, spawnSync } from 'node:child_process'
const name = `agent-office-throwaway-undo-${process.pid}`, docker = (args, input) => spawnSync('docker', args, { input, encoding: 'utf8' })
const sql = (text) => { const r = docker(['exec', '-i', name, 'psql', '-U', 'postgres', '-d', 'office', '-AtqX', '-v', 'ON_ERROR_STOP=1'], text); return r.status === 0 ? r.stdout.trim() : `REFUSED ${/ERROR:\s+(.*)/.exec(r.stderr)?.[1] ?? r.stderr}` }
let problems = 0; const test = (what, ok, detail = '') => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${what}${ok ? '' : `  ${detail}`}`) }
const schema = `
create table head (file int primary key, revision bigint not null default 0, owner int not null default 1);
create table cell (file int references head, at int, value numeric not null, primary key (file, at));
create table request (id bigint generated always as identity primary key, closed boolean not null default false);
create table change (file int references head, revision bigint, at int not null, request bigint not null references request, was numeric not null, now numeric not null, takes_back bigint references request, primary key (file, revision));
create table draft (request bigint references request, file int references head, base bigint not null, at int not null, want numeric not null, primary key (request, file, at));
create index on change (request); create index on change (file, at, revision);
insert into head select g from generate_series(1, 12) g; insert into cell select h.file, g, 100 from head h, generate_series(1, 6) g;
create function open_request() returns bigint language sql as 'insert into request default values returning id';
create function write(f int, a int, v numeric, r bigint, back bigint default null) returns void language sql as $$
  with h as (update head set revision = revision + 1 where file = f returning revision), o as (select value from cell where file = f and at = a), c as (update cell set value = v where file = f and at = a)
  insert into change select f, h.revision, a, r, o.value, v, back from h, o $$;
/** One call of a request. It waits for an undo of the same request, and is then refused. */
create function add(r bigint, f int, a int, n numeric) returns text language plpgsql as $$ begin
  perform from request where id = r and not closed for share; if not found then return 'request closed'; end if;
  perform from head where file = f for update; perform write(f, a, (select value + n from cell where file = f and at = a), r); return 'saved'; end $$;
/** The first step, saved at once. It gives back the files that have to be held. Asked twice, it gives the same list. */
create function close_request(r bigint) returns int[] language sql as $$ update request set closed = true where id = r; select coalesce(array_agg(distinct file order by file), '{}') from change where request = r $$;
/** Files are always locked in the same order, so two requests never wait for each other. The second argument says which server holds each file, as the caller believes. A file that is not in it is not held. */
create function all_held(files int[], held jsonb) returns boolean language plpgsql as $$ begin perform from head where file = any (files) order by file for update; return not exists (select from head h where file = any (files) and (held ->> h.file::text)::int is distinct from h.owner); end $$;
create function take_back(r bigint, held jsonb) returns text language plpgsql as $$ declare c record; mine bigint; shut boolean; begin
  select closed into shut from request where id = r for update; if not found then return 'unknown'; end if; if not shut then return 'not closed'; end if;
  if exists (select from change where takes_back = r) then return 'already'; end if;
  if not all_held((select coalesce(array_agg(distinct file), '{}') from change where request = r), held) then return 'not held'; end if;
  delete from draft where request = r;
  if exists (select from change d join change l on l.file = d.file and l.at = d.at and l.revision > d.revision and l.request <> r where d.request = r) then
    insert into draft select r, h.file, h.revision, d.at, d.was from (select distinct on (file, at) * from change where request = r order by file, at, revision) d join head h using (file); return 'to review'; end if;
  mine := open_request(); update request set closed = true where id = mine;
  for c in select * from change where request = r order by file, revision desc loop perform write(c.file, c.at, c.was, mine, r); end loop; return 'undone'; end $$;
/** What did not fit is one draft for all files. It is saved in one go, and only if no file has changed since it was made. */
create function save_draft(r bigint, held jsonb) returns text language plpgsql as $$ declare d record; mine bigint; begin
  perform from request where id = r for update; if not exists (select from draft where request = r) then return 'nothing to save'; end if;
  if not all_held((select array_agg(distinct file) from draft where request = r), held) then return 'not held'; end if;
  if exists (select from draft x join head h using (file) where x.request = r and x.base <> h.revision) then return 'changed since'; end if;
  mine := open_request(); for d in select * from draft where request = r order by file, at loop perform write(d.file, d.at, d.want, mine, r); end loop; delete from draft where request = r; return 'saved'; end $$;`
const at = (f, a = 1) => Number(sql(`select value from cell where file = ${f} and at = ${a}`)), open = () => Number(sql('select open_request()')), add = (r, f, n, a = 1) => sql(`select add(${r}, ${f}, ${a}, ${n})`), close = (r) => sql(`select close_request(${r})`).slice(1, -1).split(',').filter(Boolean), holding = (files, owner = 1) => `'${JSON.stringify(Object.fromEntries(files.map((f) => [f, owner])))}'`
/** What our server does: close, hold the files on the list, and only then undo. */
const back = (r, held) => { const files = close(r); return sql(`select take_back(${r}, ${held ? `'${JSON.stringify(held)}'` : holding(files)})`) }, saveDraft = (r) => sql(`select save_draft(${r}, ${holding(sql(`select string_agg(distinct file::text, ',') from draft where request = ${r}`).split(','))})`)
const start = () => { const p = docker(['run', '-d', '--rm', '--pull', 'never', '--network', 'none', '--tmpfs', '/var/lib/postgresql/data', '-e', 'POSTGRES_HOST_AUTH_METHOD=trust', '-e', 'POSTGRES_DB=office', '--name', name, 'postgres:16']); if (p.status) throw new Error(p.stderr) }
const wait = (ms) => new Promise((r) => setTimeout(r, ms)), ready = async () => { for (let i = 0; i < 100 && sql('select 1') !== '1'; i++) await wait(200) }
try {
  start(); await ready(); await wait(1200); await ready()
  const made = sql(schema.replace(/\/\*\*.*\*\//g, '')); if (made.startsWith('REFUSED')) throw new Error(made)
  console.log('One request, several calls')
  const a = open(); add(a, 1, -30); add(a, 2, 30); add(a, 1, -5); add(a, 1, 1)
  test('It is undone in both files, also where it changed one cell three times', back(a) === 'undone' && at(1) === 100 && at(2) === 100)
  test('A second click does nothing', back(a) === 'already')
  test('A call that was on its way when someone pressed undo is refused', add(a, 2, 30) === 'request closed' && at(2) === 100)
  test('The undo is a request too, so it can be undone', back(sql(`select distinct request from change where takes_back = ${a}`)) === 'undone' && at(1) === 66 && at(2) === 130)
  const b = open(), other = open(); add(b, 3, -30); add(b, 4, 30); add(other, 4, 1)
  test('If someone changed one of the files since, neither is undone. It becomes one draft for both', back(b) === 'to review' && at(3) === 70 && at(4) === 131 && sql(`select count(distinct file) from draft where request = ${b}`) === '2')
  test('And the agent cannot add to the request while the person reviews it', add(b, 3, 5) === 'request closed')
  add(other, 3, 1, 2); test('If a file changes during the review, saving the draft saves nothing', saveDraft(b) === 'changed since' && at(3) === 70 && at(4) === 131)
  test('Looked at again, it is saved in both files at once', back(b) === 'to review' && saveDraft(b) === 'saved' && at(3) === 100 && at(4) === 100 && back(b) === 'already')
  const c = open(); add(c, 5, 9); add(c, 6, 9); sql('update head set owner = 2 where file = 6')
  test('If another server has taken one of the files over, nothing is undone', back(c, { 5: 1, 6: 1 }) === 'not held' && at(5) === 109 && at(6) === 109)
  test('With the right server, it is', back(c, { 5: 1, 6: 2 }) === 'undone' && at(5) === 100 && at(6) === 100)

  // The faults that a review found in the order of the steps
  const l = open(); add(l, 1, 5, 4); add(l, 2, 5, 4); const listed = sql(`select string_agg(distinct file::text, ',') from change where request = ${l}`).split(','); add(l, 3, 5, 4); close(l)
  test('A third file that joined after the list was made, and that nobody holds: nothing is undone', sql(`select take_back(${l}, ${holding(listed)})`) === 'not held' && [1, 2, 3].every((f) => at(f, 4) === 105))
  test('An undo that did not close the request first is refused', sql(`select take_back(${open()}, '{}')`) === 'not closed')
  test('The server stopped after closing the request. The agent cannot go on with it, and pressing undo again finishes it', add(l, 4, 5, 4) === 'request closed' && close(l).join() === '1,2,3' && back(l) === 'undone' && [1, 2, 3].every((f) => at(f, 4) === 100))
  const m = open(), m2 = open(); add(m, 1, 5, 5); add(m2, 1, 1, 5); back(m); test('A draft is saved only while its files are held too', sql(`select save_draft(${m}, '{}')`) === 'not held' && saveDraft(m) === 'saved' && at(1, 5) === 100)
  const t = open(); add(t, 5, 7, 5); add(t, 6, 7, 5); const two = await Promise.all([1, 2].map(() => new Promise((done) => execFile('docker', ['exec', name, 'psql', '-U', 'postgres', '-d', 'office', '-AtqXc', `select close_request(${t})`, '-c', `select take_back(${t}, '{"5": 1, "6": 2}')`], (_e, out) => done(out.trim().split('\n').at(-1))))))
  test('Two people press undo at the same moment: it is undone once', two.sort().join() === 'already,undone' && at(5, 5) === 100 && at(6, 5) === 100, two.join())

  // Two calls at the same moment: the undo first, and a late call that has to wait for it
  const d = open(); add(d, 7, 10); const slow = new Promise((done) => execFile('docker', ['exec', name, 'psql', '-U', 'postgres', '-d', 'office', '-AtqXc', `begin; select close_request(${d}); select pg_sleep(1.5); commit; select take_back(${d}, '{"7": 1}')`], done)); await wait(600)
  const late = add(d, 8, 10); await slow; test('The late call waits for the undo, and is then refused', late === 'request closed' && at(7) === 100 && at(8) === 100, late)

  console.log('\n12 people for 8 seconds. Each request makes three calls in two files, while others undo it')
  docker(['exec', '-i', name, 'sh', '-c', 'cat > /tmp/s.sql'], `\\set f1 random(1, 12)\n\\set f2 random(1, 12)\n\\set a1 random(1, 6)\n\\set a2 random(1, 6)\n\\set n random(1, 50)\n\\set back random(0, 15)\nselect open_request() as r \\gset\nselect add(:r, :f1, :a1, -:n);\nselect add(:r, :f2, :a2, :n);\nselect :r - :back as u \\gset\nselect close_request(:u);\nselect take_back(:u, (select jsonb_object_agg(file, owner) from head));\nselect add(:r, :f1, :a1, 1);\n`)
  const many = docker(['exec', name, 'pgbench', '-U', 'postgres', '-n', '-c', '12', '-j', '4', '-T', '8', '-f', '/tmp/s.sql', 'office'])
  const undone = sql('select count(distinct takes_back) from change'), done = sql('select count(*) from change where takes_back is null'), review = sql('select count(distinct request) from draft')
  test(`${done} changes, ${undone} requests undone, and ${review} left for review. Nobody waited for each other for ever, and nothing failed`, many.status === 0 && /failed transactions: 0 /.test(many.stdout) && +undone > 200 && +review > 200, many.stderr.slice(-300))
  test('Each of them was undone completely, every change exactly once', sql(`select count(*) from (select takes_back as r, count(*) as n from change where takes_back is not null group by 1) u where n <> (select count(*) from change c where c.request = u.r) and u.r <> ${b}`) === '0')
  test('Nothing of a request was saved after its undo', sql('select count(*) from change u join change c on c.file = u.file and c.request = u.takes_back and c.revision > u.revision') === '0')
  test('What is left for review was undone nowhere', sql('select count(*) from change where takes_back in (select request from draft)') === '0')
  test('Playing the history again gives the same numbers', sql('select count(*) from cell c where value <> 100 + (select coalesce(sum(now - was), 0) from change h where h.file = c.file and h.at = c.at)') === '0')

  console.log('\nThe simple ways, on purpose')
  const e = open(); add(e, 9, -25, 2); add(e, 10, 25, 2); add(other, 10, 1, 2)
  for (const f of [9, 10]) sql(`select write(c.file, c.at, c.was, open_request(), ${e}) from change c where request = ${e} and file = ${f} and not exists (select from change l where l.file = c.file and l.at = c.at and l.revision > c.revision)`)
  test('Each file for itself: one went back and the other did not', at(9, 2) + at(10, 2) !== 201)
  const g = open(), was3 = at(11, 3); add(g, 11, 10, 3); add(g, 11, 10, 3); for (const was of sql(`select was from change where request = ${g} order by revision`).split('\n')) sql(`select write(11, 3, ${was}, open_request(), ${g})`)
  test('First change first: a cell that changed twice ends in the middle', at(11, 3) === was3 + 10)
} finally { docker(['rm', '-f', name]) }
console.log(`\n${problems} problems`); process.exitCode = problems ? 1 : 0
