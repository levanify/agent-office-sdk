import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { cellsIn, given, importCopy, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

const page = z.object({
  revision: z.number(), next: z.string().optional(),
  operations: z.array(z.object({ id: z.string(), name: z.literal('setCells'), does: z.string(), action: z.literal('edit'), permission: z.string() })),
})
it('U01 N05 exposes installed functions and binding forms without executable values [cap:SDK-FORMULAS]', () => {
  expect(workbooks).toHaveProperty('formulas')
  const catalog = workbooks.formulas(), names = catalog.map((item) => item.name)
  expect(names.length).toBeGreaterThanOrEqual(313)
  expect(new Set(names).size).toBe(names.length)
  expect(names).toEqual([...names].sort())
  expect(names).toEqual(expect.arrayContaining(['LET', 'LAMBDA', 'DEC2BIN', 'ARRAY_CONSTRAIN', 'STDEV.S']))
  expect(names).not.toContain('NEVERINSTALLED')
  expect(catalog.find((item) => item.name === 'DEC2BIN')).toMatchObject({ syntax: 'DEC2BIN(number, [number])', minimum: 1, maximum: 2 })
  const fields = { name: z.string(), syntax: z.string() }
  const definition = z.discriminatedUnion('kind', [
    z.strictObject({ ...fields, kind: z.literal('binding') }),
    z.strictObject({ ...fields, kind: z.literal('function'), minimum: z.int(), maximum: z.int(), returns: z.enum(['one', 'block', 'range']), errors: z.enum(['passed', 'swallowed']) }),
  ])
  expect(z.array(definition).parse(JSON.parse(JSON.stringify(catalog)))).toEqual(catalog)
})

it('T16 N05 discovers installed formula operations across authorized clients and applies a returned command [cap:SDK-FORMULAS] [cap:WORK-K2]', async () => {
  const files = await openFiles(), { boss, acme, origin } = files
  try {
    const agent = await agentOf(boss), http = overHttp(agent, origin).caller, mcp = overMcp(agent, origin)
    const readonly = overHttp(await agentOf(boss, true), origin).caller
    const list = { id: 'spreadsheet', what: 'capabilities', place: 'formulas', limit: 71 }
    const discover = await http.do('fetch', { ...list, place: 'setCells' })
    expect(page.parse(discover).operations[0]?.does).toContain('place "formulas"')
    let current = page.parse(await http.do('fetch', list))
    expect(current.operations).toHaveLength(71)
    expect(current.operations.every((one) => one.permission === 'requires_file')).toBe(true)
    expect(current.next).toBeDefined()
    expect(await readonly.send('fetch', { ...list, after: current.next })).toHaveProperty('refused', 'changed_since')
    const seen = [...current.operations]
    while (current.next !== undefined) {
      current = page.parse(await mcp.do('fetch', { ...list, after: current.next }))
      seen.push(...current.operations)
      expect(seen.length).toBeLessThanOrEqual(workbooks.formulas().length)
    }
    expect(seen.map((op) => op.id)).toEqual(workbooks.formulas().map((item) => 'spreadsheet.formula.' + item.name))
    expect(await http.send('fetch', { ...list, id: 'deck' })).toHaveProperty('refused', 'invalid')
    expect(await mcp.send('fetch', { ...list, place: 'spreadsheet.formula.UNKNOWN' })).toHaveProperty('refused', 'invalid')
    const id = await sheetWith(boss, 'Inputs', [[17]], acme.shared)
    const start = page.parse(await mcp.do('fetch', { ...list, id }))
    const detail = { id, what: 'capabilities', place: 'spreadsheet.formula.DEC2BIN' }
    expect(await readonly.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'denied' }] })
    const found = await http.do('fetch', detail)
    expect(found).toMatchObject({ revision: start.revision, operations: [{ permission: 'allowed', schema: { properties: { values: {} } } }] })
    const [operation] = page.parse(found).operations
    if (operation === undefined) throw new Error('Missing formula command')
    expect(operation.does).toContain('DEC2BIN(number, [number])')
    const change = await mcp.edit(id, [{ edit: operation.name, at: 'Sheet1!B1', values: [['=DEC2BIN(A1)']] }])
    expect(await http.send('fetch', { ...list, id, after: start.next })).toHaveProperty('refused', 'changed_since')
    expect(await cellsIn(http, id, 'Sheet1!B1')).toEqual([['10001']])
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    expect(await cellsIn(mcp, copy, 'Sheet1!B1')).toEqual([['10001']])
    await http.do('undo', { of: [idIn(change, 'change')] })
    expect(await cellsIn(mcp, id, 'Sheet1!B1')).toEqual([[null]])
  } finally { await files.close() }
}, 120_000)
