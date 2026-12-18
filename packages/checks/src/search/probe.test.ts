import { it } from 'vitest'
import { writeFileSync } from 'node:fs'
import { company, listIn } from '../server/test-office.ts'
import { realOffice } from '../access/office-with-real-files.ts'
import { addManyFiles } from './many-files.ts'
import { questions } from './finance-questions.ts'
import { finding } from '../../../server/src/store/together/finding.ts'
import { askedWords } from '../../../server/src/search/asked-words.ts'
import { z } from 'zod'
it('probe', async () => {
  const its = await realOffice(), acme = await company(its.office, 'acme')
  await addManyFiles(its.place, { organisation: acme.id, workspace: acme.shared, count: 9_970 })
  const said: string[] = [], all: [number, string][] = []
  for (const q of questions) { its.clock.passes(2000); const f = performance.now(); listIn(await acme.boss.do('search', { query: q.asks, limit: 5 }), 'results', z.unknown()); all.push([performance.now() - f, q.asks]) }
  all.sort((a, b) => b[0] - a[0]); said.push(all.slice(0, 12).map((a) => `${a[0].toFixed(0)} ${a[1]}`).join('\n'), `half ${all[50]?.[0]}`)
  const who = (await its.place.database.ask('select person_id, id from session limit 1'))[0] as Record<string, string>
  const pg = await import('pg'), pool = new pg.Pool({ connectionString: its.place.database.owner, max: 1 }), client = await pool.connect()
  const def = await client.query("select proname, prosrc from pg_proc where proname in ('here','me','my_session','my_grants','visible')")
  said.push(JSON.stringify(def.rows, null, 1))
  const set = [...JSON.stringify(def.rows).matchAll(/current_setting\('([^']+)'/g)].map((m) => m[1])
  said.push(JSON.stringify(set), JSON.stringify(who))
  await client.query('begin'); 
  for (const s of new Set(set)) await client.query(`select set_config('${s}', $1, true)`, [s?.includes('org') ? acme.id : s?.includes('person') || s?.includes('me') ? who['person_id'] : who['id']])
  await client.query('set local role office_rows')
  for (const query of [all[0]![1], 'Kestrel EBITDA margin']) {
    const given: Record<string, unknown> = { words: JSON.stringify(askedWords(query)), where: null, type: null, skip: 0, limit: 6 }
    const r = await client.query(`explain (analyze, buffers off, timing on) ${finding.find.run.text}`, finding.find.run.names.map((n) => given[n]))
    said.push(query, r.rows.map((x: any) => x['QUERY PLAN']).join('\n'))
  }
  await client.query('rollback'); client.release(); await pool.end(); await its.close()
  writeFileSync('/private/tmp/claude-501/s/267553163435/scratchpad/access/plan.txt', said.join('\n\n'))
}, 400_000)
