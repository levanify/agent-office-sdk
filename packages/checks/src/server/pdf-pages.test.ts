import { join } from 'node:path'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { taking, actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { type Office } from '@office/server'
import { sent } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { mixedPdf } from './mixed-pdf.cases.ts'
import { protectedPdf, readingPdfs } from './ordinary-pdf.cases.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import {
  headersOf,
  startAt,
  agentOf,
  company,
  good,
  idIn,
  joins,
  makePlace,
  openOffice,
  type Caller,
} from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
const selection = 'pdf.render {"page":1,"scale":2,"region":{"x":5,"y":3,"width":50,"height":100}}'
const example = taking({
  what: Schema.Literal('picture'),
  place: Schema.String.check(Schema.isStartingWith('pdf.render ')),
})
function size(picture: string | undefined) {
  const bytes = Buffer.from(Schema.decodeUnknownSync(Schema.String)(picture), 'base64')
  expect(bytes.subarray(1, 4).toString()).toBe('PNG')
  return [bytes.readUInt32BE(16), bytes.readUInt32BE(20)]
}

async function compare(surface: 'sdk' | 'http' | 'mcp', via: (address: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const address = 'http://127.0.0.1:' + port
  const setup = {
    files: join(place.folder, 'files'),
    record: join(place.folder, 'record'),
    address,
    port,
  }
  const enabled = { ...setup, pdfPages: true }
  let office: Office | undefined
  const rows: {
    readonly surface: string
    readonly operation: string
    readonly expected: unknown
    readonly actual: unknown
  }[] = []
  const record = (operation: string, expected: unknown, actual: unknown) => {
    expect(actual, operation).toEqual(expected)
    rows.push({ surface, operation, expected, actual })
  }
  try {
    office = (await startAt(place, setup)).office
    const team = await company(office, 'acme'),
      agent = await agentOf(team.boss)
    const file = { type: 'pdf', title: 'Two pages', in: team.shared } as const
    expect(
      await overHttp(agent, address).caller.send('create', { ...file, changeId: agent.changeId() }),
    ).toHaveProperty('refused', 'invalid')
    await office.close()
    office = (await startAt(place, enabled)).office
    const owner = agent.on(office),
      bytes = mixedPdf()
    const upload = { ...file, from: await sent(owner, 'Canvas.pdf', bytes), changeId: owner.changeId() }
    const created = await owner.send('create', upload)
    expect(created).toMatchObject({ status: 'done', type: 'pdf', revision: 0 })
    const id = idIn(good(created))
    expect(idIn(await owner.do('create', upload))).toBe(id)
    const person = await joins(office, { ...team, boss: team.boss.on(office) }, 'reader', 'viewer')
    const reader = await agentOf(person, true)
    const stranger = await agentOf((await company(office, 'other')).boss, true)
    const connect = via(address),
      client = connect(reader)
    const outline = good(await client.act('fetch', { id, what: 'outline' }))
    record(
      'tree order',
      [
        ['4 0 R', 'page 1', 'Page 1'],
        ['3 0 R', 'page 2', 'Page 2'],
      ],
      outline.outline?.map((item) => [item.id, item.place, item.title]),
    )
    const note = Schema.decodeUnknownSync(Schema.String)(outline.notes?.find((text) => text.includes('pdf.render')))
    const demo = Schema.decodeUnknownSync(example)(JSON.parse(note.slice(note.indexOf('{'))))
    const sample = good(await client.act('fetch', { id, ...demo }))
    record('discover and execute', [140, 360], size(sample.picture))
    const inspect = { id, what: 'object', place: selection } as const
    const [crop, scan, part] = await Promise.all([
      client.act('fetch', { id, what: 'picture', place: selection }),
      client.act('fetch', { id, what: 'picture', place: 'page 2' }),
      client.act('fetch', inspect),
    ])
    const vector = good(crop).picture,
      bitmap = good(scan).picture
    record(
      'concurrent page sizes',
      [
        [200, 400],
        [400, 200],
      ],
      [size(vector), size(bitmap)],
    )
    record(
      'crop transform',
      { page: 1, width: 100, height: 200, matrix: [0, 2, 2, 0, -50, -26], warnings: [] },
      good(part).objects?.[0]?.pdf,
    )
    const many = good(await client.act('fetch', { id, what: 'picture', places: ['page 2', selection] }))
    record(
      'repeat in request order',
      [true, true, 0],
      [many.pictures?.[0]?.picture === bitmap, many.pictures?.[1]?.picture === vector, many.revision],
    )
    for (const place of ['page 3', 'page 0', 'pdf.render {"page":1,"scale":0}', 'pdf.render {"page":1,"extra":1}']) {
      const result = await client.act('fetch', { id, what: 'picture', place })
      record('invalid ' + place, 'invalid', isRefusal(result) ? result.refused : 'accepted')
    }
    for (const what of ['outline', 'object', 'picture'] as const) {
      const denied = await connect(stranger).act('fetch', { id, what })
      record('tenant isolation ' + what, 'not_found', isRefusal(denied) ? denied.refused : 'allowed')
    }
    const refused = await client.act('download', { id, format: 'original' })
    record('viewer original', 'not_allowed', isRefusal(refused) ? refused.refused : 'allowed')
    const snapshot = await fetch(address + '/v1/files/' + id + '/snapshot', {
      headers: headersOf(reader.key),
    })
    expect(snapshot.status).toBe(200)
    expect(await snapshot.json()).toEqual({ pages: 2 })
    const privateCopy = { type: 'pdf', title: 'Copy', from: id }
    expect(await person.send('create', { ...privateCopy, changeId: person.changeId() })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    const copy = idIn(await owner.do('create', privateCopy))
    expect(await owner.read(copy, { what: 'picture', place: selection })).toHaveProperty('picture', vector)
    if (surface === 'http') {
      expect(await owner.send('create', { ...file, changeId: owner.changeId() })).toHaveProperty('refused', 'invalid')
      for (const [bad, why] of [
        [bytes.slice(0, 20), 'invalid'],
        [protectedPdf(await readingPdfs(), bytes, 'secret', 0), 'unsupported'],
      ] as const) {
        expect(
          await owner.send('create', { ...file, from: await sent(owner, 'Bad.pdf', bad), changeId: owner.changeId() }),
        ).toHaveProperty('refused', why)
      }
      const partial = idIn(
        await owner.do('create', { ...file, from: await sent(owner, 'Limited.pdf', mixedPdf('BT ET')) }),
      )
      expect(await owner.read(partial, { what: 'picture', place: 'page 1' })).toHaveProperty('picture', sample.picture)
      expect(await owner.send('fetch', { id: partial, what: 'picture', place: 'page 2' })).toHaveProperty(
        'refused',
        'unsupported',
      )
    }
    await office.close()
    office = (await startAt(place, enabled)).office
    const back = connect(reader.on(office))
    const reread = good(await back.act('fetch', { id, what: 'picture', place: 'page 2' }))
    record('restart unchanged', [0, true], [reread.revision, reread.picture === bitmap])
    const link = good(await connect(owner.on(office)).act('download', { id, format: 'original' }))
    const original = await fetch(Schema.decodeUnknownSync(Schema.String)(link.url))
    record('original bytes', true, Buffer.from(await original.arrayBuffer()).equals(bytes))
    process.stdout.write('PDF_PAGE_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await office?.close()
    await place.drop()
  }
}
it('L09 opens a mixed PDF with an installed client and checks viewer and original access [cap:PD-01]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(15)
  })
}, 120_000)
it('L09 compares selected pages, transforms, retry and restart over HTTP and MCP [cap:PD-01]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(http).toEqual(mcp)
}, 120_000)
