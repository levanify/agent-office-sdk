import { join } from 'node:path'
import { boardFrames, ownList, startServer, type Office } from '@office/server'
import { expect, it } from 'vitest'
import { company, good, idIn, makePlace, openOffice } from './test-office.ts'
import { sent } from './changed-in-office.ts'
import { z } from 'zod'
import { importedPdf } from './imported-pdf.cases.ts'
const one = { page: 1, x: -420, y: 190, scale: 2, mode: 'editable' }
const names = ['addFrame', 'renameFrame', 'reparentFrame', 'lockFrame']
async function setup() {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const address = 'http://127.0.0.1:' + port,
    current = await ownList()
  const start = async (names: readonly string[]) => {
    const edits = Object.fromEntries(names.map((name) => ['edit board ' + name, '2026-12-21']))
    return (
      await startServer({
        database: { owner: place.database.owner, password: place.database.password },
        files: join(place.folder, 'files'),
        record: join(place.folder, 'record'),
        host: '127.0.0.1',
        address,
        port,
        boardFrames: true,
        announced: { ...current, announced: { ...current.announced, ...edits } },
      })
    ).office
  }
  return { start, place }
}

it('A09 T13 separates imported frame identities, preserves them on retry and approves undo of only the requested Board [cap:BO-50]', async () => {
  const { start, place } = await setup()
  let host: Office | undefined
  try {
    const enabled = [...names, 'insertPicture']
    host = await start(enabled)
    const { boss, shared } = await company(host, 'distinct')
    const from = await sent(boss, 'Readable.pdf', importedPdf())
    const input = {
      title: 'Ideas',
      type: 'board',
      in: shared,
      from,
      changeId: boss.changeId(),
      boardPages: { pages: [one] },
    }
    const made = await boss.do('create', input),
      id = idIn(made)
    const other = idIn(await boss.do('create', { ...input, title: 'Second', changeId: boss.changeId() }))
    const read = async (board: string) => {
      if (!host) throw Error('No host')
      const objects = (await boss.on(host).read(board, { what: 'object' }))['objects']
      const item = z.object({ id: z.string(), frame: z.object({ parent: z.string().nullable() }) })
      const [root, child] = z.tuple([item, item]).parse(objects)
      expect(child.frame.parent).toBe(root.id)
      return [root.id, child.id]
    }
    const original = await read(id),
      separate = await read(other)
    await host.close()
    host = openOffice(place, { types: [boardFrames()] })
    expect(await boss.on(host).send('create', input)).toHaveProperty('refused', 'unsupported')
    await host.close()
    host = await start(names)
    const owner = boss.on(host)
    expect(await owner.do('create', input)).toHaveProperty('id', id)
    expect(await read(id)).toEqual(original)
    expect(await read(other)).toEqual(separate)
    const undo = await owner.do('undo', { of: [idIn(made, 'change')] })
    expect(undo).toHaveProperty('status', 'waiting_for_approval')
    good(await owner.approve(undo))
    expect(await read(id)).toEqual(original)
    expect(await owner.tryEdit(id, [{ edit: 'renameFrame', id: original[1], label: 'Not live' }])).toHaveProperty(
      'refused',
      'deleted',
    )
    expect(await read(other)).toEqual(separate)
    expect(new Set([...original, ...separate]).size).toBe(4)
  } finally {
    await host?.close()
    await place.drop()
  }
}, 120000)
