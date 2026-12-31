import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { openFiles, sheetWith, type Files } from './changed-in-office.ts'
import { idIn, type Caller, joins } from './test-office.ts'

const Dependents = giving({
  files: Schema.Array(giving({ id: Schema.String })),
  more: Schema.optional(Schema.Finite),
  todo: Schema.String,
})

describe('a model on which many files depend', () => {
  let files: Files, boss: Caller
  beforeAll(async () => {
    files = await openFiles()
    boss = files.boss
  }, 400_000)
  afterAll(async () => {
    await files.close()
  }, 60_000)
  it('L04 counts every file that shows an old number, and lists all of them when asked', async () => {
    const model = await sheetWith(boss, 'Model', [['Revenue', 120]], files.acme.shared),
      all: string[] = []
    for (let i = 0; i < 23; i++) {
      const id = idIn(await boss.do('create', { type: 'spreadsheet', title: `Uses ${i}`, in: files.acme.shared }))
      await boss.edit(id, [{ edit: 'linkTo', at: 'Sheet1!B1', artifact: model, address: 'Sheet1!B1' }])
      all.push(id)
    }
    const ask = async (more: Readonly<Record<string, unknown>> = {}, who = boss) =>
      who.do('fetch', { id: model, what: 'dependents', ...more })
    expect((await ask())['dependents']).toBeUndefined()
    const told = Schema.decodeUnknownSync(Dependents)(
      (await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[130]] }]))['dependents'],
    )
    expect([told.files.length, told.more]).toEqual([20, 3])
    expect(
      Schema.decodeUnknownSync(Dependents)((await ask())['dependents'])
        .files.map((f) => f.id)
        .toSorted(),
    ).toEqual(all.toSorted())
    const first = await ask({ limit: 10 }),
      second = await ask({ limit: 10, after: first['next'] }),
      third = await ask({ limit: 10, after: second['next'] })
    expect(
      [first, second, third]
        .map((r) => Schema.decodeUnknownSync(Dependents)(r['dependents']))
        .map((d) => [d.files.length, d.more]),
    ).toEqual([
      [10, 13],
      [10, 3],
      [3, undefined],
    ])
    expect(third['next']).toBeUndefined()
    const other = await joins(files.office, files.acme, 'olga')
    expect(await other.send('fetch', { id: model, what: 'dependents' })).toMatchObject({ refused: 'not_found' })
  }, 900_000)
})
