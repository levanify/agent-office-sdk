import { actionClient, actions, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { openFiles } from './changed-in-office.ts'
import { placesOf } from './shape-places.ts'
import { withInstalledClient } from './installed-client.ts'
import { goesLive } from './live-person.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller, origin: string) => OfficeActionClient
const action = 'deck.coedit'
const Screen = z.object({
  revision: z.number(),
  selection: z.string().optional(),
  collaborators: z.array(z.object({ name: z.string(), selection: z.string().optional() })),
})
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme, origin } = files
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Shared', in: acme.shared }))
    const box = (name: string, x: number) => ({
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      name,
      position: { x, y: 60, width: 80, height: 60 },
    })
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      box('One', 90),
      box('Two', 210),
      box('Three', 330),
    ])
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, `${surface} ${operation}`).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const reader = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      outsider = await agentOf((await company(office, 'outside')).boss)
    const agent = await agentOf(mia),
      peer = await agentOf(boss),
      first = connect(agent, origin),
      second = connect(peer, origin)
    const ask = async (command: object, client = first, who = agent, changeId = who.changeId()) =>
      client.act('session', actions.session.input.parse({ id, changeId, command: { action, ...command } }))
    const refused = async (command: object, client = first, who = agent) => {
      const reply = await ask(command, client, who)
      return isRefusal(reply) ? reply.refused : reply.status
    }
    const seen = (reply: Awaited<ReturnType<typeof ask>>) => {
      const { sequence, status, screen } = good(reply)
      const { revision, selection, collaborators } = Screen.parse(screen)
      return [status, sequence, revision, selection, collaborators.map((c) => c.selection)]
    }
    const revision = async () =>
      z.object({ revision: z.number() }).parse(await boss.do('fetch', { id, what: 'outline' })).revision
    const base = await revision()

    const key = agent.changeId(),
      join = { step: 'join', revision: base, selection: 'Slide 1/One' }
    const joined = await ask(join, first, agent, key),
      session = good(joined).session
    record('join', ['active', 1, base, 'Slide 1/One', []], seen(joined))
    record('repeat join', true, good(await ask(join, first, agent, key)).session === session)
    const other = await ask({ ...join, selection: 'Slide 1/Two' }, second, peer)
    record('second agent', ['active', 1, base, 'Slide 1/Two', ['Slide 1/One']], seen(other))
    const observe = { step: 'observe', session }
    record('see each other', ['active', 1, base, 'Slide 1/One', ['Slide 1/Two']], seen(await ask(observe)))
    record('presence is not an edit', base, await revision())

    await boss.edit(id, [
      { edit: 'groupShapes', group: true, shapes: ['Slide 1/One', 'Slide 1/Three'] },
      { edit: 'addSlide', layout: 'Blank', where: 'start' },
    ])
    const later = await revision()
    record('follow group and slide', ['active', 1, later, 'Slide 2/One', ['Slide 2/Two']], seen(await ask(observe)))
    const select = { step: 'select', session, sequence: 1, revision: later, selection: 'Slide 2' }
    record('stale revision', 'changed_since', await refused({ ...select, revision: base }))
    record('stale sequence', 'changed_since', await refused({ ...select, sequence: 2 }))
    record('missing shape', 'invalid', await refused({ ...select, selection: 'Slide 2/Nine' }))
    record('speaker notes', 'invalid', await refused({ ...select, selection: 'Slide 2/Notes' }))
    record('refusals keep selection', ['active', 1, later, 'Slide 2/One', ['Slide 2/Two']], seen(await ask(observe)))
    record('select a slide', ['active', 2, later, 'Slide 2', ['Slide 2/Two']], seen(await ask(select)))
    const again = { ...select, sequence: 2, selection: 'Slide 2/One' }
    record('select a shape', ['active', 3, later, 'Slide 2/One', ['Slide 2/Two']], seen(await ask(again)))

    record('viewer', 'not_allowed', await refused(join, connect(reader, origin), reader))
    const elsewhere = await agentOf(mia)
    record('other connection', 'not_allowed', await refused(observe, connect(elsewhere, origin), elsewhere))
    record('other tenant', 'not_found', await refused(observe, connect(outsider, origin), outsider))

    const gone = await boss.edit(id, [{ edit: 'deleteShapes', shapes: ['Slide 2/One'] }])
    record('deleted shape', undefined, Screen.parse(good(await ask(observe)).screen).selection)
    good(await boss.send('undo', { of: [idIn(gone, 'change')], changeId: boss.changeId() }))
    record('undo keeps it clear', undefined, Screen.parse(good(await ask(observe)).screen).selection)
    const left = await ask({ step: 'leave', session, sequence: 3 })
    record('leave', ['closed', 4], [good(left).status, good(left).sequence])
    record('after leaving', 'not_allowed', await refused(observe))
    const rest = { step: 'observe', session: good(other).session }
    record('others see it leave', [], Screen.parse(good(await ask(rest, second, peer)).screen).collaborators)
    process.stdout.write('DECK_COEDIT_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('E01 T12 shares slide selections between two agents that follow groups and slides from the installed SDK [cap:SL-51] [cap:ACTION-SESSION]', async () => {
  expect(await withInstalledClient(async (connect) => compare('sdk', connect))).toHaveLength(21)
}, 120000)
it('E01 T12 shares the same slide selections and refusals over HTTP and MCP [cap:SL-51] [cap:ACTION-SESSION]', async () => {
  const http = await compare('http', (who, origin) =>
    actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare('mcp', (who, origin) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
  expect(mcp).toEqual(http)
}, 120000)
it('E05 T12 saves one move while another agent selects a different shape and refuses the second move of the same shape [cap:SL-51]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme, office } = files
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Moves', in: acme.shared }))
    const box = (name: string, x: number) => ({
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      name,
      position: { x, y: 60, width: 80, height: 60 },
    })
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }, box('One', 90), box('Two', 210)])
    const agent = await agentOf(mia),
      live = goesLive(office, boss, id)
    await live.next('welcome')
    const look = async (who: Caller, shape: string) => {
      const reply = await who.do('fetch', { id, what: 'content', place: `Slide 1/${shape}` })
      return { request: idIn(reply, 'request'), seen: [idIn(reply, 'seen')], baseRevision: Number(reply['revision']) }
    }
    const before = await look(agent, 'Two'),
      mine = await look(boss, 'One'),
      late = await look(boss, 'Two')
    await agent.do('session', {
      id,
      command: { action, step: 'join', revision: before.baseRevision, selection: 'Slide 1/Two' },
    })
    const people = await live.untilHeard((heard) =>
      heard
        .flatMap((m) => (m.kind === 'people' && m.people.some((p) => p.name.endsWith('(agent)')) ? [m.people] : []))
        .at(-1),
    )
    expect(people.filter((p) => p.place?.includes('/') === true)).toHaveLength(1)
    const move = (basis: object, shape: string, x: number, who: Caller) =>
      who.send('edit', {
        id,
        ...basis,
        changeId: who.changeId(),
        edits: [{ edit: 'setPosition', shapes: [`Slide 1/${shape}`], x }],
      })
    good(await move(mine, 'One', 100, boss))
    good(await move(before, 'Two', 260, agent))
    expect(await move(late, 'Two', 400, boss)).toHaveProperty('refused', 'changed_since')
    expect(await placesOf(boss, id)).toEqual({ One: 100, Two: 260 })
    live.leave()
  } finally {
    await files.close()
  }
}, 120000)
