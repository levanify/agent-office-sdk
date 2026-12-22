import { actionClient, roomScreen, type actions, type OfficeActionClient } from '@office/core'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, emailOf, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

type Input = Extract<z.input<typeof actions.session.input>['command'], { readonly action: 'board.breakout' }>
type Connect = (who: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port
  const types = [boardFrames()]
  let office = openOffice(place, { origin, types })
  try {
    await office.listen({ port })
    const connect = via(origin)
    const team = await company(office, 'local'),
      { boss } = team

    const host = await agentOf(boss)
    const member = await joins(office, team, 'writer', 'editor')
    const writer = await agentOf(member)
    const viewer = connect(await agentOf(await joins(office, team, 'observer', 'viewer')))
    const foreign = connect(await agentOf((await company(office, 'separate')).boss))
    const organizer = connect(host),
      participant = connect(writer)
    const observations: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, actual: unknown) =>
      record(operation, expected, z.object({ refused: z.string() }).parse(actual).refused)

    const action = 'board.breakout' as const
    const watch = { action, step: 'inspect' } as const

    const frame = { edit: 'addFrame', label: 'Agenda', x: 0, y: 0, width: 160, height: 100, clip: true }
    const email = emailOf(team, 'writer')
    const seed = async (title: string, space: string) => {
      const id = idIn(await boss.do('create', { type: 'board', title, in: space }))
      await boss.edit(id, [
        { ...frame, label: title + ' work' },
        { ...frame, label: 'Outside', x: 300 },
      ])
      const [first, second] = z
        .array(z.object({ id: z.string() }))
        .parse((await boss.read(id, { what: 'object' }))['objects'])
      if (!first || !second) throw Error('No frames')
      return { id, first: first.id, second: second.id }
    }
    const { id, first: mainFrame } = await seed('Kickoff', team.shared)
    const create = async (title: string) => {
      const space = good(await office.settings.addWorkspace(boss.key, title, 'UTC')).id
      good(
        await boss.approve(await boss.do('share', { id: space, change: { kind: 'give', to: email, role: 'editor' } })),
      )
      const target = await seed(title, space)
      return { ...target, group: { id: target.id, revision: 1, frames: [target.first], members: [email] } }
    }
    const a = await create('Group A'),
      b = await create('Group B')
    const info = good(await participant.act('fetch', { id, what: 'outline' }))
    record(
      'discovery',
      true,
      info.notes?.some((n) => n.includes(action) && n.includes('boardRoom')),
    )
    const send = (command: Input) => participant.act('session', { id, command, changeId: writer.changeId() })
    const manage = (command: Input) => organizer.act('session', { id, command, changeId: host.changeId() })
    const start = { action, step: 'start' as const, revision: 1, groups: [a.group, b.group] }
    refusal('viewer', 'not_allowed', await viewer.act('session', { id, command: watch, changeId: host.changeId() }))
    refusal(
      'another tenant',
      'not_found',
      await foreign.act('session', { id, command: watch, changeId: host.changeId() }),
    )
    refusal('stale room', 'changed_since', await manage({ ...start, groups: [{ ...a.group, revision: 0 }] }))
    refusal('duplicate room', 'invalid', await manage({ ...start, groups: [a.group, a.group] }))
    refusal('main as room', 'invalid', await manage({ ...start, groups: [{ ...a.group, id, frames: [mainFrame] }] }))
    const setup = good(organizer.prepare('session', { id, command: start, changeId: host.changeId() }))
    const open = good(await setup.send())
    const screen = (reply: typeof open) => roomScreen.parse(reply.screen)
    const session = open.session
    record(
      'open and retry',
      [true, 1, true],
      [screen(open).host, open.sequence, good(await setup.send()).session === session],
    )
    const available = good(await send(watch))
    record(
      'assigned rooms',
      [false, ['Group A', 'Group B'], true],
      [screen(available).host, screen(available).groups.map((g) => g.title), available.session === session],
    )
    const join = { action, step: 'join', session, room: a.id, sequence: 1, revision: 1, mainFrame } as const
    const entry = good(participant.prepare('session', { id, command: join, changeId: writer.changeId() }))
    const current = good(await entry.send())
    record(
      'first room',
      [2, true, ['Group A work'], true],
      [
        current.sequence,
        screen(current).current?.id === a.id,
        screen(current).current?.frames.map((f) => f.label),
        screen(current).mainFrame === mainFrame,
      ],
    )
    record('retry first room', 2, good(await entry.send()).sequence)
    refusal('stale connection position', 'changed_since', await send(join))
    refusal('only organizer may end', 'not_allowed', await send({ action, step: 'close', session, sequence: 2 }))
    const seen = good(await participant.act('fetch', { id: a.id, what: 'object', place: a.first }))
    const proposal = () => ({
      id: a.id,
      request: seen.request,
      seen: [seen.seen],
      changeId: writer.changeId(),
      exactRevision: true,
      baseRevision: 1,
      boardRoom: { id, session, sequence: 2 },
      edits: [{ edit: 'renameFrame', id: a.first, label: 'Ready' }],
    })
    refusal('exact required', 'invalid', await participant.act('edit', { ...proposal(), exactRevision: false }))
    refusal('draft', 'invalid', await participant.act('edit', { ...proposal(), draft: 'new' }))
    refusal(
      'wrong room',
      'not_allowed',
      await participant.act('edit', {
        ...proposal(),
        id: b.id,
        edits: [{ edit: 'renameFrame', id: b.first, label: 'No' }],
      }),
    )
    refusal(
      'outside room',
      'not_allowed',
      await participant.act('edit', { ...proposal(), edits: [{ edit: 'renameFrame', id: a.second, label: 'No' }] }),
    )
    refusal('unrelated command', 'invalid', await participant.act('edit', { ...proposal(), edits: [frame] }))
    const rename = good(participant.prepare('edit', proposal()))
    const change = good(await rename.send())
    record('edit and retry', [2, true], [change.revision, good(await rename.send()).change === change.change])
    refusal('stale child', 'changed_since', await participant.act('edit', proposal()))
    const read = async () => screen(good(await send(watch))).current?.frames.map((f) => f.label)
    record('room edit', ['Ready'], await read())
    const back = good(await participant.act('undo', { of: [idIn(change, 'change')], changeId: writer.changeId() }))
    record('undo', ['Group A work'], await read())
    good(await participant.act('undo', { of: [idIn(back, 'change')], changeId: writer.changeId() }))
    record('redo', ['Ready'], await read())
    const switched = good(await send({ ...join, room: b.id, sequence: 2 }))
    record(
      'switch rooms',
      [3, true, ['Group B work'], true],
      [
        switched.sequence,
        screen(switched).current?.id === b.id,
        await read(),
        screen(switched).mainFrame === mainFrame,
      ],
    )
    refusal('old room retry', 'changed_since', await rename.send())
    const backToMain = good(await send({ action, step: 'leave', session, sequence: 3 }))
    record(
      'return',
      [4, true, true],
      [backToMain.sequence, screen(backToMain).current === undefined, screen(backToMain).mainFrame === mainFrame],
    )
    record('main unchanged', ['Kickoff work', 'Outside'], await boss.lines(id))
    record('room persisted', ['Ready', 'Outside'], await boss.lines(a.id))
    record('host end', 'closed', good(await manage({ action, step: 'close', session, sequence: 1 })).status)
    refusal('meeting ended', 'not_allowed', await send(watch))
    refusal('closed join retry', 'not_allowed', await entry.send())
    process.stdout.write('BO36_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((o) => o.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 A02 compares Board room selection, bounded saves and return to main on the installed SDK [cap:BO-36]', async () => {
  await withInstalledClient(async (connect) =>
    expect(await compare('sdk', () => connect)).toContainEqual(['Ready', 'Outside']),
  )
}, 120000)
it('T16 A02 compares Board room selection, bounded saves and return to main across HTTP and MCP [cap:BO-36]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
