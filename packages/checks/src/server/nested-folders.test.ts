import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, listIn, numberIn } from './test-office.ts'

it('G01 preserves nested folder identities through moves, name collisions, limits and undo [cap:ACTION-EDIT]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, origin } = files
    const agent = await agentOf(boss)
    const web = overHttp(agent, origin).caller
    const mcp = overMcp(agent, origin)
    const root = acme.shared
    const create = (title: string, inside: string) => web.do('create', { type: 'folder', title, in: inside })
    const read = (id: string) => mcp.do('fetch', { id, what: 'items' })
    const items = async (id: string) =>
      listIn(await read(id), 'items', Schema.Struct({ id: Schema.String, title: Schema.String }))
    const edit = (value: Readonly<Record<string, unknown>>) => agent.tryEdit(root, [value])
    const a = idIn(await create('Café', root))
    const b = idIn(await create('Review', root))
    const child = idIn(await create('Draft', a))
    expect(await create('CAFE\u0301', root)).toMatchObject({ id: a, existed: true })
    const prior = numberIn(await read(root))
    for (const name of ['CAFÉ', 'Cafe\u0301', '', 'Two/Parts'])
      expect(await edit({ edit: 'renameFolder', id: b, name })).toMatchObject({ refused: 'invalid' })
    for (const operation of [
      { edit: 'moveItems', ids: [child, child], in: b },
      { edit: 'moveItems', ids: [a], in: child },
      { edit: 'removeEmptyFolder', id: a },
    ])
      expect(await edit(operation)).toMatchObject({ refused: 'invalid' })
    expect(numberIn(await read(root))).toEqual(prior)
    expect(await items(a)).toEqual([{ id: child, title: 'Draft' }])
    expect(await items(b)).toEqual([])
    const foreign = await company(files.office, 'other')
    expect(await foreign.boss.send('fetch', { id: a, what: 'items' })).toMatchObject({ refused: 'not_found' })
    good(await edit({ edit: 'moveItems', ids: [child], in: b }))
    good(await edit({ edit: 'renameFolder', id: child, name: 'Report' }))
    expect(await items(a)).toEqual([])
    expect(await items(b)).toEqual([{ id: child, title: 'Report' }])
    const removed = good(await edit({ edit: 'removeEmptyFolder', id: child }))
    expect(await items(b)).toEqual([])
    await agent.do('undo', { of: [idIn(removed, 'change')] })
    expect(await items(b)).toEqual([{ id: child, title: 'Report' }])
    let parent = child
    for (let depth = 3; depth <= 10; depth++) parent = idIn(await create('Level ' + String(depth), parent))
    expect(
      await web.send('create', { type: 'folder', title: 'Excess', in: parent, changeId: web.changeId() }),
    ).toMatchObject({ refused: 'invalid' })
    expect(await items(parent)).toEqual([])
  } finally {
    await files.close()
  }
}, 120000)
