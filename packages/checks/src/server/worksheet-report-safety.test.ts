import { actionClient, isRefusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { agentOf, good, idIn } from './test-office.ts'

const fields = (count: number) =>
  Array.from({ length: count }, (_, i) => ({ input: 'item' + i, at: 'Sheet1!A' + (i + 1) }))
it('T12 refuses malformed or unbounded report inputs before any request [cap:SH-83]', async () => {
  const client = actionClient(async () => {
    throw new Error('Invalid recipes should not reach the host')
  })
  const base = {
    id: 'a_synthetic',
    mode: 'preview',
    changeId: 'g1-run',
    revision: 1,
    recipe: fields(1),
    inputs: { item0: 1 },
  } as const
  const excess = fields(65)
  const invalid = [
    { recipe: [] },
    { recipe: excess, inputs: Object.fromEntries(excess.map(({ input }, i) => [input, i])) },
    { recipe: [...fields(1), { input: 'item0', at: 'Sheet1!B1' }] },
    { recipe: [...fields(1), { input: 'item1', at: "'Sheet1'!$a$1" }], inputs: { item0: 10, item1: 11 } },
    ...[
      'A1',
      'Sheet1!',
      'Sheet1!A:A',
      'Sheet1!A1:A1',
      'Sheet1!A1:A2',
      'Sheet1!A$$1',
      'Sheet1!A0',
      'Sheet1!A1048577',
      'Sheet1!XFE1',
    ].map((at) => ({ recipe: [{ input: 'item0', at }] })),
    { inputs: {} },
    { inputs: { item0: 1, extra: 2 } },
    ...[Number.NaN, Infinity, 'x'.repeat(2001)].map((item0) => ({ inputs: { item0 } })),
    { script: 'return 1' },
    { recipe: [{ input: 'item0', at: 'Sheet1!A1', edit: 'setStyle' }] },
    { revision: -1 },
  ]
  for (const entry of invalid) {
    const result = await workbooks.prepareReport(client, { ...base, ...entry })
    expect(isRefusal(result) ? result.refused : 'prepared').toBe('invalid')
  }
})
it('T12 writes 64 report values together with formula-looking text kept literal and one history item [cap:SH-83]', async () => {
  const files = await openFiles()
  try {
    const { mia, boss, acme } = files
    const who = await agentOf(mia),
      client = actionClient((name, body) => who.send(name, body))
    const id = await sheetWith(boss, 'Limits', [[10], [20], [30], [40]], acme.shared)
    const read = async () => good(await client.act('fetch', { id, what: 'content', place: 'Sheet1!A1:A64' }))
    const before = await read(),
      recipe = fields(64)
    const values = ['=2+2', true, null, 'A'.repeat(2000), ...Array.from({ length: 60 }, (_, i) => i + 5)]
    const inputs = Object.fromEntries(recipe.map(({ input }, i) => [input, values[i] ?? null]))
    const prepared = good(
      await workbooks.prepareReport(client, {
        id,
        mode: 'apply',
        changeId: who.changeId(),
        revision: before.revision,
        recipe,
        inputs,
      }),
    )
    inputs['item0'] = 'replacement'
    const result = good(await prepared.send()),
      change = idIn(result, 'change')
    const after = await read()
    expect(after.revision).toBe(before.revision + 1)
    expect(after.cells?.map((row) => row[0]?.value ?? null)).toEqual(values)
    expect(after.cells?.[0]?.[0]?.formula).toBeUndefined()
    const history = good(await client.act('fetch', { id, what: 'history' }))
    expect(history.changes?.filter((item) => item.id === change)).toHaveLength(1)
    good(await client.act('undo', { of: [change], changeId: who.changeId() }))
    expect((await read()).cells).toEqual(before.cells)
  } finally {
    await files.close()
  }
}, 120000)
