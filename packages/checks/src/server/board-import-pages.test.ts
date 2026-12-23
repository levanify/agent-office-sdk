import { join } from 'node:path'
import { actionClient, OpenArtifact, type BoardPlacement, type OfficeActionClient } from '@office/core'
import { ownList, startServer, type Office } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

import { deck, writeOffice } from '@office/deck'
import { shelfContext } from '@office/draw'
import { sent } from './changed-in-office.ts'
import { importedPdf } from './imported-pdf.cases.ts'
import { mixedPdf } from './mixed-pdf.cases.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

type Connect = (who: Caller) => OfficeActionClient
const rejected = z.object({ refused: z.string() })
type Observe = (operation: string, expected: unknown, actual: unknown) => void

function presentation() {
  const output = new OpenArtifact(deck, deck.empty('Agenda'))
  const context = shelfContext()
  const made = output.request(
    [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addShape',
        kind: 'text',
        slide: 'Slide 1',
        name: 'Notes',
        text: 'Plan',
        position: { x: 30, y: 45, width: 120, height: 60 },
      },
      { edit: 'setNotes', slide: 'Slide 1', text: 'Private speaker notes' },
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addShape',
        kind: 'text',
        slide: 'Slide 2',
        name: 'Omitted',
        text: 'Leave out',
        position: { x: 30, y: 45, width: 120, height: 60 },
      },
    ],
    context,
    { now: context.now, fresh: 'no' },
  )
  if ('refusal' in made) throw Error(made.refusal.message)
  return good(writeOffice(output.reader, { copy: 'full', format: 'office', place: undefined, title: 'Run' })).bytes
}
async function exercise(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const address = 'http://127.0.0.1:' + port,
    current = await ownList()
  const declared = Object.fromEntries(
    ['addFrame', 'reparentFrame', 'insertPicture', 'lockFrame', 'renameFrame'].map((name) => [
      'edit board ' + name,
      '2026-12-21',
    ]),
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

    const from = await sent(editor, 'Scenes.pdf', mixedPdf())
    const pptx = await sent(editor, 'Agenda.pptx', presentation())
    const copy = await sent(editor, 'Letters.pdf', importedPdf())
    const cover = { page: 1, x: -10, y: 40, scale: 1, mode: 'backdrop' as const }
    const slide = { page: 1, file: pptx, x: 100, y: 40, scale: 0.5, mode: 'editable' as const }
    const pdf = { page: 2, file: copy, x: -10, y: 300, scale: 2, mode: 'editable' as const }
    const pages: BoardPlacement[] = [cover, slide, pdf, { ...slide, y: 550, mode: 'backdrop' as const }]
    const request = { type: 'board' as const, title: 'Pages', in: team.shared, from, boardPages: { pages } }
    const run = (who: Caller) => client(who).act('create', { ...request, changeId: who.changeId() })
    const deny = (operation: string, expected: string, reply: unknown) =>
      record(operation, expected, rejected.parse(reply).refused)
    deny('viewer', 'not_allowed', await run(viewer))
    deny('tenant', 'not_found', await run(outsider))
    const invalid = async (operation: string, reason: string, input: Partial<typeof request>) =>
      deny(operation, reason, await client(editor).act('create', { ...request, ...input, changeId: editor.changeId() }))
    await invalid('first file required', 'invalid', { boardPages: { pages: [slide] } })
    await invalid('unknown slide', 'invalid', { boardPages: { pages: [cover, { ...slide, page: 3 }] } })
    await invalid('no editable image', 'unsupported', { boardPages: { pages: [{ ...cover, mode: 'editable' }] } })
    await invalid('hidden PDF text', 'unsupported', { boardPages: { pages: [cover, { ...pdf, page: 3 }] } })
    const prepared = good(client(editor).prepare('create', { ...request, changeId: editor.changeId() }))
    const made = good(await prepared.send())
    const id = idIn(made)
    record('save once', [0, true], [made.revision, good(await prepared.send()).id === id])
    record(
      'warnings',
      [true, true],
      [
        made.notes?.some((n) => n.includes('locked picture backdrop')),
        made.notes?.some((n) => n.includes('editable text')),
      ],
    )
    const read = async () => good(await client(viewer).act('fetch', { id, what: 'object' }))
    const state = await read()
    record('omit private content', false, /Leave out|Private speaker notes|SECRET|AB AB ab/.test(JSON.stringify(state)))
    const objects = state.objects ?? []
    const [image, root, text, page, line, still] = objects
    if (!image || !root || !text || !page || !line || !still) throw Error('Incomplete placement')
    record('visible objects', 6, objects.length)
    record(
      'rotated PDF',
      ['PDF page 1', -10, 40, 70, 180, true, 'image/png'],
      [
        image.text,
        image.frame?.x,
        image.frame?.y,
        image.frame?.width,
        image.frame?.height,
        image.frame?.locked,
        image.frame?.picture?.type,
      ],
    )
    record(
      'slide text',
      ['Plan', 115, 62.5, 60, 30, false, true],
      [
        text.text,
        text.frame?.x,
        text.frame?.y,
        text.frame?.width,
        text.frame?.height,
        text.frame?.locked,
        text.frame?.parent === root.id,
      ],
    )
    record(
      'PDF text',
      ['AB BA', 30, 400, false, true],
      [line.text, line.frame?.x, line.frame?.y, line.frame?.locked, line.frame?.parent === page.id],
    )
    record(
      'slide image',
      ['PowerPoint slide 1', 100, 550, true, 'image/png'],
      [still.text, still.frame?.x, still.frame?.y, still.frame?.locked, still.frame?.picture?.type],
    )
    deny('no source files', 'not_found', await client(editor).act('download', { id, format: 'original' }))
    const rename = async (target: string, baseRevision: number) => {
      const source = good(await client(editor).act('fetch', { id, what: 'object', place: target }))
      return client(editor).act('edit', {
        id,
        baseRevision,
        exactRevision: true,
        edits: [{ edit: 'renameFrame', id: target, label: 'Updated' }],
        seen: [source.seen],
        request: source.request,
        changeId: editor.changeId(),
      })
    }
    deny('locked', 'locked', await rename(image.id, 0))
    const changed = good(await rename(text.id, 0))
    deny('stale', 'changed_since', await rename(line.id, 0))
    record(
      'editable',
      ['Updated', 'AB BA'],
      (await read()).objects?.filter((o) => o.id === text.id || o.id === line.id).map((o) => o.text),
    )
    await service.close()
    service = await start()
    record(
      'reopen',
      true,
      (await read()).objects?.some((o) => o.id === text.id && o.frame?.parent === root.id && o.text === 'Updated'),
    )
    const undo = good(await client(editor).act('undo', { of: [idIn(changed, 'change')], changeId: editor.changeId() }))
    record('undo', 'Plan', (await read()).objects?.find((o) => o.id === text.id)?.text)
    good(await client(editor).act('undo', { of: [idIn(undo, 'change')], changeId: editor.changeId() }))
    record('redo', 3, (await read()).revision)
    process.stdout.write('BO50_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await close()
  }
}
it('T13 A02 imports real PDF and PPTX pages as Board pictures and text with the installed client [cap:BO-50]', async () => {
  await withInstalledClient(async (connect) =>
    expect(await exercise('sdk', () => connect)).toContainEqual(['Updated', 'AB BA']),
  )
}, 120000)
it('T16 A02 checks the same Board page import over HTTP and MCP through worker restart and undo [cap:BO-50]', async () => {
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
