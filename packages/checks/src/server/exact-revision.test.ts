import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, numberIn, type Caller } from './test-office.ts'

const cell = (value: number, at = 'Sheet1!A1') => ({ edit: 'setCells', at, values: [[value]] })

async function proposal(who: Caller, id: string) {
  const read = await who.read(id, { place: 'Sheet1!A1' })
  return { id, baseRevision: numberIn(read), changeId: who.changeId(), request: idIn(read, 'request'), seen: [idIn(read, 'seen')], edits: [cell(12)] }
}

it('T03 refuses unrelated intervening commits only for exact main revisions over HTTP and MCP [cap:ACTION-EDIT]', async () => {
  const files = await openFiles(), { boss, mia, origin, acme } = files
  try {
    const agent = await agentOf(boss), http = overHttp(agent, origin), mcp = overMcp(agent, origin)
    for (const first of [http.caller, mcp]) {
      const second = first === mcp ? http.caller : mcp
      const id = await sheetWith(boss, 'Exact', [[3, 4]], acme.shared)
      const before = await proposal(first, id)
      await mia.edit(id, [cell(8, 'Sheet1!B1')])
      expect(await second.send('edit', { ...before, exactRevision: true })).toMatchObject({ refused: 'changed_since' })
      if (second === http.caller) expect(http.status()).toBe(409)
      expect(await cellsIn(first, id, 'Sheet1!A1:B1')).toEqual([[3, 8]])
      expect(numberIn(await boss.read(id))).toBe(before.baseRevision + 1)
      const normal = { ...before, changeId: first.changeId(), ...(first === mcp ? { exactRevision: false } : {}) }
      expect(await second.send('edit', normal)).toMatchObject({ status: 'done', revision: before.baseRevision + 2 })
      expect(await cellsIn(first, id, 'Sheet1!A1:B1')).toEqual([[12, 8]])
    }
  } finally { await files.close() }
}, 90_000)

it('T21 recovers an exact commit by change ID after later writes and undoes once [cap:ACTION-EDIT]', async () => {
  const files = await openFiles(), { boss, mia, origin, acme } = files
  try {
    const agent = await agentOf(boss), http = overHttp(agent, origin).caller, mcp = overMcp(agent, origin)
    const id = await sheetWith(boss, 'Replay', [[3, 4]], acme.shared)
    const edit = { ...await proposal(http, id), exactRevision: true }
    const saved = await http.send('edit', edit)
    expect(saved).toMatchObject({ status: 'done', revision: edit.baseRevision + 1 })
    const change = idIn(good(saved), 'change')
    await mia.edit(id, [cell(8, 'Sheet1!B1')])
    expect(await mcp.send('edit', edit)).toMatchObject({ status: 'done', change })
    expect(numberIn(await boss.read(id))).toBe(edit.baseRevision + 2)
    await boss.do('undo', { of: [change] })
    expect(await cellsIn(http, id, 'Sheet1!A1:B1')).toEqual([[3, 8]])
  } finally { await files.close() }
}, 90_000)

it('T13 confines exact edits to main file contents and checks authority [cap:ACTION-EDIT]', async () => {
  const files = await openFiles(), { boss, origin, acme } = files
  try {
    const id = await sheetWith(boss, 'Scope', [[3]], acme.shared)
    const http = overHttp(boss, origin).caller, mcp = overMcp(boss, origin)
    const draft = idIn(await boss.edit(id, [cell(5)], { draft: 'new' }), 'draft')
    for (const who of [http, mcp]) {
      const exactRevision = true
      expect(await who.tryEdit(id, [cell(7)], { exactRevision: 1 })).toMatchObject({ refused: 'invalid' })
      expect(await who.tryEdit(id, [cell(7)], { exactRevision, baseRevision: 100 })).toMatchObject({ refused: 'changed_since' })
      for (const branch of ['new', draft]) expect(await who.tryEdit(id, [cell(7)], { exactRevision, draft: branch })).toMatchObject({ refused: 'unsupported' })
      expect(await who.tryEdit(id, [{ edit: 'rename', title: 'New' }], { exactRevision })).toMatchObject({ refused: 'unsupported' })
      expect(await who.tryEdit(acme.shared, [{ edit: 'addFolder', name: 'New' }], { exactRevision })).toMatchObject({ refused: 'unsupported' })
    }
    const readonly = overHttp(await agentOf(boss, true), origin).caller
    expect(await readonly.tryEdit(id, [cell(7)], { exactRevision: true })).toMatchObject({ refused: 'not_allowed' })
    const other = await company(files.office, 'other'), outsider = other.boss
    const own = await sheetWith(outsider, 'Independent', [[2]], other.shared)
    expect(await outsider.send('edit', { ...await proposal(outsider, own), id, baseRevision: 0, exactRevision: true })).toMatchObject({ refused: 'not_found' })
    expect(await cellsIn(boss, id, 'Sheet1!A1')).toEqual([[3]])
    expect(await cellsIn(boss, id, 'Sheet1!A1', { draft })).toEqual([[5]])
  } finally { await files.close() }
}, 90_000)
