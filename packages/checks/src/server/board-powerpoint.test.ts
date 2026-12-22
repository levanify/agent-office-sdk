import { join } from 'node:path'
import { actionClient, type OfficeActionClient } from '@office/core'
import { ownList, startServer, type Office } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

import { boardPowerPoint } from '@office/board'
import { readDeck, shapesOn } from '@office/deck'
import { at, faultsOfFile, unpackFiles, textOfBytes, textOf } from '@office/ooxml'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

type Connect = (who: Caller) => OfficeActionClient
const rejected = z.object({ refused: z.string() })
type Observe = (operation: string, expected: unknown, actual: unknown) => void

async function exercise(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const address = 'http://127.0.0.1:' + port,
    current = await ownList()
  const declared = Object.fromEntries(
    ['addFrame', 'reparentFrame', 'hideFrame', 'renameFrame'].map((name) => ['edit board ' + name, '2026-12-21']),
  )
  const start = async () =>
    (
      await startServer({
        database: { owner: place.database.owner, password: place.database.password },
        files: join(place.folder, 'files'),
        record: join(place.folder, 'record'),
        host: '127.0.0.1',
        address,
        port,
        boardFrames: true,
        announced: { ...current, announced: { ...current.announced, ...declared } },
      })
    ).office
  let service: Office | undefined
  const close = async () => {
    await service?.close()
    await place.drop()
  }
  try {
    service = await start()
    const team = await company(service, 'layout'),
      editor = await agentOf(team.boss)
    const viewer = await agentOf(await joins(service, team, 'reader', 'viewer'))
    const outsider = await agentOf((await company(service, 'separate')).boss)
    const connect = via(address)
    const client = (who: Caller) => {
      if (!service) throw Error('Missing open service')
      return connect(who.on(service))
    }
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record: Observe = (operation, expected, actual) => {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const id = idIn(await team.boss.do('create', { type: 'board', title: 'Layout', in: team.shared }))
    const inspect = async () => good(await client(viewer).act('fetch', { id, what: 'object' }))
    const root = { edit: 'addFrame', x: 1e10, y: 200, width: 240, height: 160, label: 'Roadmap', clip: true }
    await team.boss.edit(id, [
      root,
      { ...root, x: root.x + 20, y: 245, label: 'Step', width: 120, height: 60 },
      { ...root, x: root.x + 220, y: 210, label: 'Cut material', width: 60, height: 50 },
      { ...root, y: 245, label: 'Hidden text' },
      { ...root, y: 290, label: 'Omitted' },
    ])
    const [a, b, c, d] = z
      .tuple([z.string(), z.string(), z.string(), z.string(), z.string()])
      .parse((await inspect()).objects?.map((item) => item.id))
    await team.boss.edit(id, [
      ...[b, c, d].map((child) => ({ edit: 'reparentFrame', id: child, parent: a })),
      { edit: 'hideFrame', id: d, hidden: true },
    ])
    const info = good(await client(viewer).act('fetch', { id, what: 'outline' }))
    record(
      'outline teaches download',
      true,
      info.notes?.some((n) => n.includes('board.pptx:1:b_1,b_2')),
    )
    const input = { id, ...good(boardPowerPoint({ frames: [a], scale: 2 })) }
    record('foreign denied', 'not_found', rejected.parse(await client(outsider).act('download', input)).refused)
    record(
      'viewer history denied',
      'not_allowed',
      rejected.parse(await client(viewer).act('download', { ...input, revision: 1 })).refused,
    )
    record(
      'reject child selection',
      'invalid',
      rejected.parse(await client(editor).act('download', { ...input, place: 'board.pptx:1:' + b })).refused,
    )
    record(
      'reject implicit Board office',
      'unsupported',
      rejected.parse(await client(editor).act('download', { id, format: 'office' })).refused,
    )
    const exported = async (who: Caller, revision?: number) => {
      const reply = good(
        await client(who).act('download', { ...input, ...(revision === undefined ? {} : { revision }) }),
      )
      const result = await fetch(idIn(reply, 'url'))
      expect(result.status).toBe(200)
      expect(result.headers.get('content-disposition')).toContain('.pptx')
      const bytes = new Uint8Array(await result.arrayBuffer())
      expect(faultsOfFile(bytes)).toEqual([])
      const parts = unpackFiles(bytes)
      const xml = [...parts]
        .filter(([name]) => name.endsWith('.xml'))
        .map(([, part]) => textOfBytes(part))
        .join(' ')
      expect(xml).not.toMatch(/Hidden text|Omitted|Cut material/)
      const { deck } = readDeck(bytes, 'Review')
      const slides = deck.slides.map((entry) => shapesOn(deck.tree(entry.path)))
      const labels = slides.flatMap((items) =>
        items.filter((item) => item.kind === 'shape').map((item) => textOf(at(item.element, 'p:txBody'))),
      )
      const image = slides[0]?.find((item) => item.kind === 'picture')
      expect(image?.name).toBe(c)
      expect(at(image?.element, 'p:spPr', 'a:xfrm', 'a:ext')?.attributes).toMatchObject({ cx: '508000', cy: '1270000' })
      return [
        reply.revision,
        reply.copy,
        slides.map((items) => items.map((item) => item.kind)),
        labels,
        reply.notExact?.length,
        reply.notExact?.[0] === 'Slide 1 · ' + c + ' is a picture to preserve clipping.',
      ]
    }
    const expected = (revision: number, copy: string, label: string) => [
      revision,
      copy,
      [['group', 'shape', 'shape', 'picture']],
      ['Roadmap', label],
      1,
      true,
    ]
    record('viewer clean copy', expected(2, 'clean', 'Step'), await exported(viewer))
    record('retry same contents', expected(2, 'clean', 'Step'), await exported(viewer))
    const edit = await team.boss.edit(id, [{ edit: 'renameFrame', id: b, label: 'Changed' }])
    record('concurrent revision isolated', expected(2, 'full', 'Step'), await exported(editor, 2))
    record('current changed label', expected(3, 'full', 'Changed'), await exported(editor))
    await service.close()
    service = await start()
    record('restart', expected(3, 'clean', 'Changed'), await exported(viewer))
    await team.boss.on(service).do('undo', { of: [idIn(edit, 'change')], changeId: team.boss.changeId() })
    record('undo labels', expected(4, 'clean', 'Step'), await exported(viewer))
    record('unchanged revision', 4, (await inspect()).revision)
    process.stdout.write('BO49_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await close()
  }
}
it('T13 A02 exports a Board through an installed typed client and opens its editable shapes and clipped pictures [cap:BO-49]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(12))
}, 120000)
it('T13 A02 exports the same Board selection over HTTP and MCP after restart and undo [cap:BO-49]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
