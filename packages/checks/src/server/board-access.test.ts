import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { goesLive } from './live-person.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { Caller, agentOf, company, emailOf, good, idIn, joins, makePlace, openOffice } from './test-office.ts'

const frame = z.object({ text: z.string(), frame: z.object({ x: z.number(), y: z.number() }) })
const readPage = z.object({ revision: z.int(), objects: z.array(frame), next: z.string().optional() })
const listed = z.object({ notes: z.tuple([z.string()]) })
const input = z.strictObject({ what: z.literal('object'), place: z.string().startsWith('board.viewport:') })
const denial = z.strictObject({
  refused: z.string(),
  message: z.string(),
  old: z.array(z.never()).optional(),
  tryAgainIn: z.undefined().optional(),
})
type Ask = {
  readonly id: string
  readonly what?: 'object'
  readonly place?: string
  readonly limit?: number
  readonly after?: string
}
type Read = (who: Caller, ask: Ask, expired?: boolean) => Promise<unknown>

async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Read) {
  const place = await makePlace(),
    first = openOffice(place)
  const { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port
  const office = openOffice(place, { types: [boardFrames()], origin })
  try {
    await office.listen({ port })
    const team = await company(office, 'local'),
      { boss } = team
    const id = idIn(await boss.do('create', { type: 'board', title: 'Regions', in: team.shared }))
    const left = { edit: 'addFrame', x: -120, y: 10, width: 80, height: 40, label: 'Left', clip: true }
    await boss.edit(id, [left, { ...left, x: 100, label: 'Right' }])
    const read = via(origin)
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
    const open = async (who: Caller, label: string) => {
      const [note] = listed.parse(await read(who, { id })).notes
      const example = input.parse(JSON.parse(note.slice(note.indexOf('{'))))
      const ask = { id, ...example, limit: 1 }
      const firstPage = readPage.parse(await read(who, ask))
      const next = { ...ask, after: z.string().parse(firstPage.next) }
      const secondPage = readPage.parse(await read(who, next))
      expect(firstPage.revision).toBe(1)
      expect(secondPage.revision).toBe(1)
      const objects = [...firstPage.objects, ...secondPage.objects].map(({ text, frame: { x, y } }) => [text, x, y])
      record(
        label + ' before',
        [
          ['Left', -120, 10],
          ['Right', 100, 10],
        ],
        objects,
      )
      return async (reason: 'not_found' | 'no_session') => {
        for (const [name, request] of [
          ['fresh', ask],
          ['continuation', next],
        ] as const) {
          const refused = denial.parse(await read(who, request, reason === 'no_session'))
          expect(refused.message).not.toMatch(/Left|Right|Regions/)
          record(label + ' ' + name, reason, refused.refused)
        }
      }
    }
    const reader = await joins(office, team, 'reader', 'viewer')
    const live = goesLive(office, reader, id)
    try {
      expect(await live.next('welcome')).toMatchObject({ role: 'viewer' })
      const check = await open(await agentOf(reader, true), 'withdrawn')
      const removal = await boss.do('share', {
        id: team.shared,
        change: { kind: 'remove', from: emailOf(team, 'reader') },
      })
      good(await boss.approve(removal))
      expect(await live.next('closed')).toEqual({ kind: 'closed', why: 'no_access' })
      await check('not_found')
    } finally {
      live.leave()
    }
    const second = await joins(office, team, 'second', 'viewer')
    const requested = good(
      await office.signIn.askFor(second.key, {
        kind: 'agent',
        onlyReads: true,
        app: 'viewer',
        appName: 'Board reader',
        resource: '',
        days: 1,
      }),
    )
    const grant = good(await office.signIn.start(requested.arrival, requested.says.print))
    const check = await open(new Caller(office, grant.key), 'expired')
    const expired = await place.database.ask(
      "update session set ends_at = now() - interval '1 second' where organisation_id = $1 and kind = 'agent' and app_name = 'Board reader' and ends_at > now() returning 1 as expired",
      [team.id],
    )
    expect(expired).toEqual([{ expired: 1 }])
    await check('no_session')
    const current = readPage.parse(await boss.read(id, { what: 'object' }))
    expect(current.revision).toBe(1)
    expect(current.objects.map((row) => row.text)).toEqual(['Left', 'Right'])
    process.stdout.write('BO01_ACCESS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}

it('P03 T06 stops private Board reads on viewer withdrawal and session expiry in the installed SDK [cap:BO-01]', async () => {
  await withInstalledClient(async (connect) => {
    const result = await compare('sdk', () => (who, ask) => connect(who).act('fetch', ask))
    expect(result).toHaveLength(6)
  })
}, 120_000)

it('P03 T06 stops private Board reads on viewer withdrawal and session expiry over HTTP and MCP [cap:BO-01]', async () => {
  const http = await compare('http', (origin) => async (who, ask, expired) => {
    const via = overHttp(who, origin)
    const reply = await via.caller.send('fetch', ask)
    if (expired) expect(via.status()).toBe(401)
    return reply
  })
  const mcp = await compare('mcp', (origin) => async (who, ask, expired) => {
    if (!expired) return overMcp(who, origin).send('fetch', ask)
    const response = await askMcp(origin, who.key, 'tools/call', { name: 'fetch', arguments: ask })
    expect(response.status).toBe(401)
    return z.strictObject({ error: denial }).parse(response.json).error
  })
  expect(mcp).toEqual(http)
}, 120_000)
