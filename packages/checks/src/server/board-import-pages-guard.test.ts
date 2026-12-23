import { join } from 'node:path'
import { ownList, startServer, type Office } from '@office/server'
import { expect, it } from 'vitest'
import { company, good, idIn, joins, makePlace, openOffice } from './test-office.ts'
import { sent } from './changed-in-office.ts'
import { mixedPdf } from './mixed-pdf.cases.ts'
const one = { page: 1, x: -420, y: 190, scale: 2, mode: 'backdrop' }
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
it('T13 A02 offers board.importPages only with installed layout commands and keeps plain uploads unsupported [cap:BO-50]', async () => {
  const { start, place } = await setup()
  let host: Office | undefined
  try {
    host = await start(names)
    const team = await company(host, 'pages'),
      { boss, shared } = team
    const title = 'Imported pages'
    const id = idIn(await boss.do('create', { type: 'board', title: 'Team', in: shared }))
    const from = await sent(boss, 'Target.pdf', mixedPdf())
    const request = { type: 'board', title, in: shared, from }
    const command = { ...request, boardPages: { pages: [one] } }
    expect(JSON.stringify(await boss.read(id, { what: 'outline' }))).not.toContain('board.importPages')
    expect(await boss.send('create', { ...command, changeId: boss.changeId() })).toHaveProperty('refused')
    await host.close()
    host = await start([...names, 'insertPicture'])
    const editor = boss.on(host)
    expect(await editor.send('create', { ...request, changeId: editor.changeId() })).toHaveProperty(
      'refused',
      'unsupported',
    )
    expect(JSON.stringify(await editor.read(id, { what: 'outline' }))).toContain('board.importPages')
    const upload = { ...command, changeId: editor.changeId() }
    const made = good(await editor.send('create', upload))
    expect(made).toMatchObject({ type: 'board', status: 'done', revision: 0 })
    const board = idIn(made)
    expect(await editor.send('create', upload)).toHaveProperty('id', board)
    const parts = await editor.read(board, { what: 'object' })
    expect(parts['objects']).toMatchObject([
      { frame: { x: -420, y: 190, width: 140, height: 360, locked: true, picture: { type: 'image/png' } } },
    ])
    expect(await editor.send('download', { id: board, format: 'original' })).toHaveProperty('refused')
  } finally {
    await host?.close()
    await place.drop()
  }
}, 120000)
it('P03 T06 checks ownership on every Board page upload before creating any frames [cap:BO-50]', async () => {
  const { start, place } = await setup()
  const office = await start([...names, 'insertPicture'])
  try {
    const team = await company(office, 'reader'),
      { boss, shared } = team
    const peer = await joins(office, team, 'peer', 'editor'),
      external = await company(office, 'other')
    const from = await sent(boss, 'A.pdf', mixedPdf())
    const own = { type: 'board', in: shared, title: 'Request', from }
    for (const other of [peer, external.boss]) {
      const file = await sent(other, 'B.pdf', mixedPdf())
      const boardPages = { pages: [one, { ...one, x: 70, file }] }
      const answer = await boss.send('create', { ...own, boardPages, changeId: boss.changeId() })
      expect(answer).toHaveProperty('refused', 'not_found')
      expect(JSON.stringify(answer)).not.toContain('B.pdf')
    }
    const pending = idIn(await boss.do('upload', { name: 'pending.pdf', size: 24 }), 'uploadId')
    expect(
      await boss.send('create', {
        ...own,
        boardPages: { pages: [one, { ...one, file: pending }] },
        changeId: boss.changeId(),
      }),
    ).toHaveProperty('refused', 'invalid')
    expect(
      await boss.send('create', {
        ...own,
        boardPages: { pages: [one, { ...one, page: 42 }] },
        changeId: boss.changeId(),
      }),
    ).toHaveProperty('refused', 'invalid')
    expect(
      await boss.send('create', {
        ...own,
        boardPages: { pages: [one, { ...one, page: 2, mode: 'editable' }] },
        changeId: boss.changeId(),
      }),
    ).toHaveProperty('refused', 'unsupported')
    const board = idIn(await boss.do('create', { ...own, boardPages: { pages: [one] } }))
    expect(await boss.read(board, { what: 'object' })).toHaveProperty('revision', 0)
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
