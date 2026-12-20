import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, idIn, joins } from './test-office.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const text = 'Accrual excludes freight', cell = 'Sheet1!B2'
it('S26 inspects a plain note on an empty moved cell after undo and XLSX reopen [cap:SH-65]', () => {
  const host = { context: shelfContext }, book = workbooks.create('Expenses', host)
  done(book.edit([{ edit: 'setNote', cell, text }]))
  const noted = { state: 'empty', note: text }
  const original = done(book.objects(cell)).objects[0]
  expect(original?.cell).toMatchObject(noted)
  expect(book.edit([{ edit: 'addComment', at: cell, text: 'Which month?' }])).toMatchObject({ refused: 'in_the_way' })
  done(book.edit([{ edit: 'insertRows', before: 'Sheet1!2', count: 1 }]))
  const moved = 'Sheet1!B3'
  expect(done(book.objects(moved)).objects[0]).toMatchObject({ id: original?.id, cell: noted })
  done(book.undo())
  expect(done(book.objects(cell)).objects[0]?.cell).toMatchObject(noted)
  done(book.redo())
  for (const mode of ['full', 'clean'] as const) {
    const copy = done(workbooks.importOffice(done(book.exportOffice(mode)).bytes, 'Expenses.xlsx', host))
    const found = done(copy.objects(moved)).objects[0]?.cell
    if (mode === 'full') expect(found).toMatchObject(noted)
    else expect(found).not.toHaveProperty('note')
    copy.dispose()
  }
  book.dispose()
})

it('S26 P05 T16 keeps plain note inspection private across HTTP and MCP retries [cap:SH-65]', async () => {
  const files = await openFiles(), { boss, acme, origin, office } = files
  try {
    const auth = await agentOf(boss), http = overHttp(auth, origin).caller, mcp = overMcp(auth, origin)
    const id = await sheetWith(boss, 'Expenses', [[1, 2], [3, 4]], acme.shared)
    const ask = { id, what: 'object', place: cell }
    const read = await http.do('fetch', { ...ask, place: 'Sheet1!B1:B2', limit: 1 })
    const input = { id, baseRevision: read['revision'], request: idIn(read, 'request'), seen: [idIn(read, 'seen')], changeId: mcp.changeId(), edits: [{ edit: 'setNote', cell, text }] }
    const result = await mcp.do('edit', input)
    expect(await http.do('edit', input)).toMatchObject({ revision: result['revision'], change: idIn(result, 'change') })
    const expected = { objects: [{ place: cell, cell: { value: 4, note: text } }] }
    expect(await http.do('fetch', ask)).toMatchObject(expected)
    expect(await mcp.do('fetch', ask)).toMatchObject(expected)
    expect(await http.send('fetch', { ...ask, place: 'Sheet1!B1:B2', limit: 1, after: idIn(read, 'next') })).toHaveProperty('refused', 'changed_since')
    for (const what of ['content', 'comments']) expect(JSON.stringify(await mcp.do('fetch', { id, what }))).not.toContain(text)
    for (const role of ['viewer', 'commenter']) {
      const restricted = await agentOf(await joins(office, acme, role, role))
      for (const channel of [overHttp(restricted, origin).caller, overMcp(restricted, origin)]) {
        const reply = await channel.do('fetch', ask)
        expect(reply).toMatchObject({ objects: [{ cell: { value: 4 } }] })
        expect(JSON.stringify(reply)).not.toContain(text)
        expect(await channel.tryEdit(id, [{ edit: 'setNote', cell, text: null }])).toHaveProperty('refused', 'not_allowed')
      }
    }
    const other = await company(office, 'unrelated')
    expect(await overMcp(await agentOf(other.boss), origin).send('fetch', ask)).toHaveProperty('refused')
    await http.edit(id, [{ edit: 'setNote', cell, text: null }])
    const after = await mcp.do('fetch', ask)
    expect(after).toMatchObject({ objects: [{ cell: { value: 4 } }] })
    expect(JSON.stringify(after)).not.toContain(text)
  } finally { await files.close() }
}, 120_000)
