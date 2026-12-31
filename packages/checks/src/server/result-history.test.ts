import { joinedTypes } from '@office/server'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy, inOffice, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, joins, listIn, numberIn, openOffice, type Caller } from './test-office.ts'

const place = 'Sheet1!B1:B3'
const state = Schema.Struct({
  state: Schema.String,
  formula: Schema.String,
  value: Schema.optional(Schema.Unknown),
  lastKnown: Schema.optional(Schema.Unknown),
})
const warning = Schema.Struct({
  place: Schema.String,
  state: Schema.String,
  lastKnown: Schema.optional(Schema.Unknown),
})
async function check(who: Caller, id: string, revision: number | undefined) {
  const past = revision !== undefined
  const version = past ? { revision } : {}
  const read = await who.read(id, { place, ...version })
  expect(listIn(read, 'cells', Schema.Array(state)).flat()).toEqual([
    past
      ? { state: 'out_of_date', lastKnown: 20, formula: '=ACMEPRICE("price",A1)' }
      : { state: 'saved', value: 20, formula: '=ACMEPRICE("price",A1)' },
    { state: 'saved', value: 21, formula: '=ACMEPRICE("price",A2)' },
    { state: 'missing', formula: '=ACMEPRICE("price",A3)' },
  ])
  const copy = await who.do('download', { id, format: 'office', ...version })
  expect(numberIn(copy)).toBe(numberIn(read))
  const missing = { place: 'Sheet1!B3', state: 'missing' }
  expect(listIn(copy, 'notCurrent', warning)).toEqual(
    past ? [{ place: 'Sheet1!B1', state: 'out_of_date', lastKnown: 20 }, missing] : [missing],
  )
}
it('N20 preserves saved, missing and stale results in reopened versions and downloads [cap:ACTION-FETCH]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, origin } = files
    const original = await sheetWith(
      boss,
      'Inputs',
      [
        [10, '=A1*2'],
        [7, '=A2*3'],
        [2, '=A3*4'],
      ],
      acme.shared,
    )
    const bytes = inOffice(await given(boss, original), (text, path) =>
      path === 'xl/worksheets/sheet1.xml'
        ? text
            .replace('<f>A1*2</f>', '<f>ACMEPRICE("price",A1)</f>')
            .replace('<f>A2*3</f>', '<f>ACMEPRICE("price",A2)</f>')
            .replace('<f>A3*4</f><v>8</v>', '<f>ACMEPRICE("price",A3)</f>')
        : text,
    )
    const id = await importCopy(boss, original, 'xlsx', bytes, acme.shared)
    const revision = numberIn(await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[11]] }]))
    const before = await boss.read(id, { place })
    await boss.edit(id, [{ edit: 'confirmResults', range: 'Sheet1!B1', oldIsFine: true }])
    const reopened = openOffice(files.place, {
      types: await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)),
      origin,
      server: 'reopened',
    })
    try {
      await check(boss.on(reopened), id, revision)
      await check(boss.on(reopened), id, undefined)
    } finally {
      await reopened.close()
    }
    const agent = await agentOf(boss)
    for (const who of [agent, overHttp(agent, origin).caller, overMcp(agent, origin)]) {
      await check(who, id, revision)
      await check(who, id, undefined)
      expect((await who.read(id, { place, revision }))['cells']).toEqual(before['cells'])
    }
    const viewer = await joins(files.office, acme, 'observer', 'viewer')
    expect(await viewer.send('fetch', { id, what: 'content', revision, place })).toMatchObject({
      refused: 'not_allowed',
    })
    for (const version of [{ revision }, {}]) {
      const sheet = OfficePackage.open(await given(boss, id, version)).text('xl/worksheets/sheet1.xml')
      expect(sheet).toContain('ACMEPRICE("price",A1)</f><v>' + ('revision' in version ? '#N/A' : '20') + '</v>')
      expect(sheet).toContain('ACMEPRICE("price",A2)</f><v>21</v>')
      expect(sheet).toContain('ACMEPRICE("price",A3)</f><v>#N/A</v>')
    }
  } finally {
    await files.close()
  }
}, 120000)
