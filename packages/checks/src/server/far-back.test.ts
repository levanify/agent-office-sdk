import type { Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { company, good, listIn, numberIn, type Caller, type Company } from './test-office.ts'
import { sheetWith } from './changed-in-office.ts'

const pairs = 6_000,
  State = giving({ state: Schema.String, value: Schema.optional(Schema.Unknown) }),
  Change = giving({ id: Schema.String, says: Schema.String, revision: Schema.Finite })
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
    for (const n of [2, 3])
      newest = numberIn(await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[n]] }]))
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[2]] }])
    const { ask } = its.place.database
    await ask(
      `insert into change select (jsonb_populate_record(c, jsonb_build_object('id', c.id || 'x' || n, 'change_id', c.change_id || 'x' || n, 'revision', c.revision + 2 * n))).* from change c, generate_series(1, ${pairs}) n where artifact_id = $1 and revision in ($2::bigint, $2::bigint + 1)`,
      [id, newest],
    )
    newest += 1 + 2 * pairs
    await ask('update artifact set revision = $2, server_until = null where id = $1', [id, newest])
  }, 400_000)
  afterAll(async () => {
    await its.close()
  })
  const cells = async (): Promise<readonly unknown[]> =>
    listIn(await boss.read(id, { place: 'Sheet1!A1:C2' }), 'cells', Schema.Array(State))
      .flat()
      .map((c) => c.value)

  it('E07 goes back over more than 12,000 changes, with the numbers of that version, and forward again', async () => {
    expect(await cells()).toEqual([undefined, undefined, undefined, 2, 20, 'second'])
    const first = listIn(await boss.do('fetch', { id, what: 'history', limit: 200 }), 'changes', Change).length
    expect(first).toBe(200)
    const back = await boss.do('restore', { id, revision: 1, baseRevision: newest })
    expect(back).toMatchObject({ status: 'done', revision: newest + 1 })
    expect(await cells()).toEqual([1, 10, 'first', undefined, undefined, undefined])
    const [latest] = listIn(await boss.do('fetch', { id, what: 'history', limit: 1 }), 'changes', Change)
    expect(latest?.says).toBe('Went back to version 1')
    good(await boss.send('undo', { of: [latest?.id], changeId: boss.changeId() }))
    expect(await cells()).toEqual([undefined, undefined, undefined, 2, 20, 'second'])
  }, 600_000)
})
