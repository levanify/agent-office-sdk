import { viewport } from '@office/board'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

const far = 1_000_000_000_000
const frame = z.object({
  x: z.number(),
  y: z.number(),
  width: z.number(),
  height: z.number(),
  parent: z.string().nullable(),
})
const item = z.object({ id: z.string(), place: z.string(), kind: z.literal('frame'), text: z.string(), frame })
const page = z.object({ revision: z.int(), objects: z.array(item), next: z.string().optional() })
const outline = z.object({
  notes: z.tuple([z.string()]),
  outline: z.array(z.object({ id: z.string(), title: z.string() })),
})
const refusal = z.strictObject({
  refused: z.string(),
  message: z.string(),
  old: z.array(z.never()),
  tryAgainIn: z.undefined().optional(),
})
type Request = {
  readonly id: string
  readonly what?: 'outline' | 'object'
  readonly place?: string
  readonly limit?: number
  readonly after?: string
}
type Read = (who: Caller, ask: Request | { readonly type: 'board' }) => Promise<unknown>
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Read) {
  const place = await makePlace(),
    first = openOffice(place)
  const { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port,
    office = openOffice(place, { types: [boardFrames()], origin })
  try {
    await office.listen({ port })
    const own = await company(office, 'local'),
      { boss } = own,
      reader = await agentOf(await joins(office, own, 'reader', 'viewer'), true)
    const outsider = await agentOf((await company(office, 'separate')).boss, true),
      read = via(origin)
    const created = idIn(await boss.do('create', { type: 'board', title: 'Regions', in: own.shared }))
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const found = z
      .object({ results: z.tuple([z.object({ id: z.string(), type: z.string(), title: z.string() })]) })
      .parse(await read(reader, { type: 'board' }))
    const [{ id, type, title }] = found.results
    expect(id).toBe(created)
    record('find board', { type: 'board', title: 'Regions' }, { type, title })
    const discover = outline.parse(await read(reader, { id }))
    expect(discover.outline).toEqual([])
    const [note] = discover.notes
    const example = z
      .strictObject({ what: z.literal('object'), place: z.string() })
      .parse(JSON.parse(note.slice(note.indexOf('{'))))
    const prefix = example.place.slice(0, example.place.indexOf('{'))
    record('discover viewer read', { what: 'object', prefix: 'board.viewport:' }, { what: example.what, prefix })
    const empty = page.parse(await read(reader, { id, ...example }))
    record('empty board', { revision: 0, objects: [] }, { revision: empty.revision, objects: empty.objects })
    const east = { edit: 'addFrame', label: 'East', x: far, y: -far, width: 200, height: 100, clip: true }
    await boss.edit(id, [
      east,
      { ...east, label: 'Detail', x: far + 160, y: -far + 20, width: 80, height: 30 },
      { ...east, label: 'West', x: -far, y: far },
    ])
    const names = outline.parse(await read(reader, { id, what: 'outline' })).outline
    const byName = (title: string) => z.string().parse(names.find((row) => row.title === title)?.id)
    const byId = (key: string) => z.string().parse(names.find((row) => row.id === key)?.title)
    expect(new Set(names.map((row) => row.id)).size).toBe(3)
    await boss.edit(id, [{ edit: 'reparentFrame', id: byName('Detail'), parent: byName('East') }])
    const region = (x: number, y: number, zoom: number) => {
      const camera = { center: { x, y }, width: 400, height: 200, zoom }
      const request = good(viewport(camera)).request
      expect(request.what).toBe(example.what)
      expect(request.place.startsWith(prefix)).toBe(true)
      expect(z.json().parse(JSON.parse(request.place.slice(prefix.length)))).toEqual(camera)
      return request.place
    }
    const eastView = region(far + 40, -far + 40, 1),
      westView = region(-far + 40, far + 40, 1)
    const ask = (at: string) => ({ id, what: example.what, place: at })
    async function visible(operation: string, at: string, revision: number, entries: readonly unknown[]) {
      const reply = page.parse(await read(reader, ask(at)))
      expect(reply.next).toBeUndefined()
      const actual = reply.objects.map(({ id, place, text, frame: { parent, x, y, width, height } }) => {
        expect(place).toBe(id)
        expect(byId(id)).toBe(text)
        return [text, parent === null ? null : byId(parent), x, y, width, height]
      })
      record(operation, { revision, entries }, { revision: reply.revision, entries: actual })
    }
    const root = ['East', null, far, -far, 200, 100],
      child = ['Detail', 'East', far + 160, -far + 20, 80, 30]
    await visible('east', eastView, 2, [root, child])
    await visible('repeat east', eastView, 2, [root, child])
    await visible('zoom in', region(far + 40, -far + 40, 4), 2, [root])
    await visible('pan west', westView, 2, [['West', null, -far, far, 200, 100]])
    await visible('outside clip', region(far + 225, -far + 35, 10), 2, [])
    const firstPage = page.parse(await read(reader, { ...ask(eastView), limit: 1 }))
    const continuation = { ...ask(eastView), limit: 1, after: z.string().parse(firstPage.next) }
    const next = page.parse(await read(reader, continuation))
    record(
      'continue east',
      ['East', 'Detail'],
      [...firstPage.objects, ...next.objects].map((row) => byId(row.id)),
    )
    async function refused(operation: string, who: Caller, input: Request, reason: string) {
      const denied = refusal.parse(await read(who, input))
      expect(denied.message).not.toMatch(/East|Detail|West|Regions/)
      record(operation, reason, denied.refused)
    }
    await refused('changed camera', reader, { ...continuation, place: westView }, 'changed_since')
    await refused(
      'invalid scale',
      reader,
      ask(prefix + JSON.stringify({ center: { x: 0, y: 0 }, width: 400, height: 200, zoom: 0 })),
      'invalid',
    )
    await refused('other tenant', outsider, ask(eastView), 'not_found')
    await boss.edit(id, [{ edit: 'moveFrame', id: byName('East'), x: far + 20, y: -far + 10 }])
    await refused('changed revision', reader, continuation, 'changed_since')
    await visible('after move', eastView, 3, [
      ['East', null, far + 20, -far + 10, 200, 100],
      ['Detail', 'East', far + 180, -far + 30, 80, 30],
    ])
    process.stdout.write('BO01_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}

it('T13 discovers and reads private Board regions through an installed typed viewer [cap:BO-01]', async () => {
  await withInstalledClient(async (connect) => {
    const actual = await compare(
      'sdk',
      () => (who, ask) => ('id' in ask ? connect(who).act('fetch', ask) : connect(who).act('search', ask)),
    )
    expect(actual).toHaveLength(14)
  })
}, 120_000)

it('T06 T13 discovers and reads private Board regions over HTTP and MCP [cap:BO-01]', async () => {
  const http = await compare(
    'http',
    (origin) => (who, ask) => overHttp(who, origin).caller.send('id' in ask ? 'fetch' : 'search', ask),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who, ask) => overMcp(who, origin).send('id' in ask ? 'fetch' : 'search', ask),
  )
  expect(mcp).toEqual(http)
}, 120_000)
