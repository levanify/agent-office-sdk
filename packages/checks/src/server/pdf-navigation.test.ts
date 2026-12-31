import { readAs, actionClient, actions, isRefusal, type OfficeActionClient } from '@office/core'
import { pdfPages } from '@office/server'
import { expect, it, vi } from 'vitest'
import { Result, Schema } from 'effect'
import { sent } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { mixedPdf } from './mixed-pdf.cases.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

const action = 'pdf.navigate'
const view = { page: 1, zoom: 1 }
const start = { action, step: 'start', revision: 0, view } as const
const target = { page: 1, zoom: 2, position: { x: 20, y: 30 }, anchor: { x: 44, y: 71 } }
const screen = Schema.Struct({
  page: Schema.Int,
  zoom: Schema.Finite,
  canBack: Schema.Boolean,
  canForward: Schema.Boolean,
  frame: Schema.Struct({ x: Schema.Finite, y: Schema.Finite, width: Schema.Finite, height: Schema.Finite }),
  matrix: Schema.Array(Schema.Finite),
  inverse: Schema.Array(Schema.Finite),
})

it('T12 validates private PDF navigation alongside explicit deck consent [cap:ACTION-SESSION] [cap:PD-03]', () => {
  const accepts = (command: unknown) =>
    Result.isSuccess(readAs(actions.session.input, { id: 'a_1', changeId: 'g1-go', command }))
  expect(accepts(start)).toBe(true)
  const set = { action, step: 'set', session: 's_1', sequence: 1, view: target }
  expect(accepts(set)).toBe(true)
  for (const bad of [
    { ...start, revision: -1 },
    { ...start, view: { ...view, zoom: 17 } },
    { ...set, view: { ...view, position: target.position } },
    { ...set, sequence: 0 },
    { ...set, session: undefined },
  ]) {
    expect(accepts(bad)).toBe(false)
  }
  const presentation = { action: 'start', screen: { slide: 'one', black: false } }
  expect(accepts(presentation)).toBe(false)
  expect(accepts({ ...presentation, allowControl: true })).toBe(true)
})

type Connect = (who: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port
  const launch = () => openOffice(place, { types: [pdfPages()], origin })
  let office = launch()
  try {
    await office.listen({ port })
    const team = await company(office, 'reader'),
      connect = via(origin)
    const editor = await agentOf(team.boss)
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Pages',
        from: await sent(team.boss, 'Pages.pdf', mixedPdf()),
        in: team.shared,
      }),
    )
    const client = connect(editor)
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
    const outline = good(await client.act('fetch', { id, what: 'outline' }))
    const note = outline.notes?.find((text) => text.includes(action))
    expect(typeof note).toBe('string')
    const text = Schema.decodeUnknownSync(Schema.String)(note)
    const example = Schema.decodeUnknownSync(Schema.Struct({ command: Schema.Unknown }))(
      JSON.parse(text.slice(text.indexOf('{'))),
    )
    record('session discovery', start, example.command)
    const ask = (command: unknown, who = client, changeId = editor.changeId()) =>
      who.act('session', Schema.decodeUnknownSync(actions.session.input)({ id, changeId, command }))
    const active = good(await ask(example.command))
    const session = active.session
    const inspect = { action, step: 'inspect', session }
    const set = { action, step: 'set', session, sequence: 1, view: target }
    const once = editor.changeId()
    const moved = good(await ask(set, client, once))
    const frame = Schema.decodeUnknownSync(screen)(moved.screen)
    record(
      'rotated anchor',
      {
        page: 1,
        zoom: 2,
        canBack: true,
        canForward: false,
        frame: { x: 24, y: 51, width: 140, height: 360 },
        matrix: [0, 2, 2, 0, -16, 31],
        inverse: [0, 0.5, 0.5, 0, -15.5, 8],
      },
      frame,
    )
    const retried = good(await ask(set, client, once))
    record('same change twice', [2, true], [retried.sequence, retried.session === session])
    const refused = async (operation: string, why: string, command: unknown, who = client) => {
      const result = await ask(command, who)
      record(operation, why, isRefusal(result) ? result.refused : 'accepted')
    }
    await refused('stale sequence', 'changed_since', set)
    await refused('invalid page', 'invalid', { ...set, sequence: 2, view: { page: 3, zoom: 1 } })
    await refused('point outside crop', 'invalid', {
      ...set,
      sequence: 2,
      view: { ...target, position: { x: 1, y: 2 } },
    })
    await refused('stale revision', 'changed_since', { ...start, revision: 5 })
    const peer = await agentOf(await joins(office, team, 'peer', 'editor'))
    const guest = await agentOf(await joins(office, team, 'guest', 'viewer'))
    const other = await agentOf((await company(office, 'other')).boss)
    await refused('another editor', 'not_allowed', inspect, connect(peer))
    await refused('same user other token', 'not_allowed', inspect, connect(await agentOf(team.boss)))
    await refused('viewer control', 'not_allowed', start, connect(guest))
    await refused('other organization', 'not_found', inspect, connect(other))
    const change = { ...set, sequence: 2, view: { page: 2, zoom: 1 } }
    const race = await Promise.all([ask(change), ask(change)])
    record(
      'concurrent motion',
      ['3', 'changed_since'],
      race.map((reply) => (isRefusal(reply) ? reply.refused : String(reply.sequence))).sort(),
    )
    const position = async (step: string, sequence?: number) => {
      const result = good(await ask({ action, step, session, ...(sequence === undefined ? {} : { sequence }) }))
      const { page, zoom, canBack, canForward } = Schema.decodeUnknownSync(screen)(result.screen)
      return [result.sequence, page, zoom, canBack, canForward]
    }
    record('poll current page', [3, 2, 1, true, false], await position('poll'))
    record('restore zoom', [4, 1, 2, true, true], await position('back', 3))
    record('resume session', [4, 1, 2, true, true], await position('resume'))
    record('forward page', [5, 2, 1, true, false], await position('forward', 4))
    record('close session', 'closed', good(await ask({ action, step: 'close', session, sequence: 5 })).status)
    await refused('cannot reopen closed session', 'not_allowed', inspect)
    const last = good(await ask(start))
    const resume = { action, step: 'resume', session: last.session }
    if (surface === 'http') {
      vi.useFakeTimers({ toFake: ['Date'] })
      try {
        vi.setSystemTime(Date.parse(last.expires) + 1)
        expect(await ask(resume)).toHaveProperty('refused', 'not_allowed')
      } finally {
        vi.useRealTimers()
      }
    }
    await office.close()
    office = launch()
    await office.listen({ port })
    const back = connect(editor.on(office))
    await refused('restart ends session', 'not_allowed', resume, back)
    record('no file edits', 0, good(await back.act('fetch', { id, what: 'outline' })).revision)
    process.stdout.write('PDF_NAV_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}

it('L09 navigates a private PDF session using the installed action client [cap:PD-03]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(20)
  })
}, 120_000)
it('L09 compares anchored PDF navigation, expiry and isolated histories over HTTP and MCP [cap:PD-03]', async () => {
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
