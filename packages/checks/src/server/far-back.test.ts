import type { Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { company, good, listIn, numberIn, type Caller, type Company } from './test-office.ts'
import { sheetWith } from './changed-in-office.ts'

const pairs = 6_000, State = z.looseObject({ state: z.string(), value: z.unknown().optional() }), Change = z.looseObject({ id: z.string(), says: z.string(), revision: z.number() })
describe('a file with a very long history', () => {
  let its: RealOffice, office: Office, acme: Company, boss: Caller, id: string, newest: number
  beforeAll(async () => {
    its = await realOffice()
    office = its.office
    acme = await company(office, 'acme')
    boss = acme.boss
    id = await sheetWith(boss, 'Long', [[1, '=A1*10', 'first']], acme.shared)
    await boss.edit(id, [{ edit: 'insertRows', before: 'Sheet1!1', count: 1 }])
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!C2', values: [['second']] }])
    for (const n of [2, 3]) newest = numberIn(await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[n]] }]))
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[2]] }])
    const { ask } = its.place.database
    await ask(`insert into change select (jsonb_populate_record(c, jsonb_build_object('id', c.id || 'x' || n, 'change_id', c.change_id || 'x' || n, 'revision', c.revision + 2 * n))).* from change c, generate_series(1, ${pairs}) n where artifact_id = $1 and revision in ($2::bigint, $2::bigint + 1)`, [id, newest])
    newest += 1 + 2 * pairs
    await ask('update artifact set revision = $2, server_until = null where id = $1', [id, newest])
  }, 400_000)
  afterAll(async () => { await its.close() })
  const cells = async (): Promise<readonly unknown[]> => listIn(await boss.read(id, { place: 'Sheet1!A1:C2' }), 'cells', z.array(State)).flat().map((c) => c.value)

  it('E07 goes back over more than 12,000 changes, with the numbers of that version, and forward again', async () => {
    expect(await cells()).toEqual([undefined, undefined, undefined, 2, 20, 'second'])
    const first = listIn(await boss.do('fetch', { id, what: 'history', limit: 200 }), 'changes', Change).length
    expect(first).toBe(200)
    const { appendFileSync } = await import('node:fs'), { monitorEventLoopDelay } = await import('node:perf_hooks'), m = monitorEventLoopDelay({ resolution: 5 }), t0 = performance.now(); m.enable()
    const back = await boss.do('restore', { id, revision: 1, baseRevision: newest })
    appendFileSync('/private/tmp/claude-501/s/267553163435/scratchpad/server-two/timing.txt', `restore ${Math.round(performance.now() - t0)} ms, longest stop ${Math.round(m.max / 1e6)} ms, p50 ${Math.round(m.percentile(50) / 1e6)} p99 ${Math.round(m.percentile(99) / 1e6)} cpu ${process.cpuUsage().user / 1e3}\n`)
    expect(back).toMatchObject({ status: 'done', revision: newest + 1 })
    expect(await cells()).toEqual([1, 10, 'first', undefined, undefined, undefined])
    const [latest] = listIn(await boss.do('fetch', { id, what: 'history', limit: 1 }), 'changes', Change)
    expect(latest?.says).toBe('Went back to version 1')
    good(await boss.send('undo', { of: [latest?.id], changeId: boss.changeId() }))
    expect(await cells()).toEqual([undefined, undefined, undefined, 2, 20, 'second'])
  }, 600_000)
})
