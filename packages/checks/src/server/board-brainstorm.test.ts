import { actionClient, boardScreen, type actions, type OfficeActionClient } from '@office/core'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

type Input = Extract<z.input<typeof actions.session.input>['command'], { readonly action: 'board.brainstorm' }>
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
    const owner = await agentOf(boss),
      reader = await agentOf(await joins(office, team, 'reader', 'viewer'))
    const foreign = connect(await agentOf((await company(office, 'separate')).boss))
    let writer = connect(owner),
      viewer = connect(reader)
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
    const id = idIn(await boss.do('create', { type: 'board', title: 'Ideas', in: team.shared }))
    const peer = connect(await agentOf(boss))
    const action = 'board.brainstorm' as const
    const start = { action, step: 'start', revision: 0, scope: 'board' } as const
    const info = good(await writer.act('fetch', { id, what: 'outline' }))
    record(
      'discovery',
      true,
      info.notes?.some((note) => note.includes(action) && note.includes('boardReveal')),
    )
    refusal('viewer', 'not_allowed', await viewer.act('session', { id, changeId: reader.changeId(), command: start }))
    refusal('tenant', 'not_found', await foreign.act('session', { id, changeId: owner.changeId(), command: start }))
    const begin = good(writer.prepare('session', { id, changeId: owner.changeId(), command: start }))
    const opening = good(await begin.send()),
      session = opening.session
    record('retry opening', [1, true], [opening.sequence, good(await begin.send()).session === session])
    const inspect = { action, step: 'inspect', session } as const
    const edits = ['Review', 'Plan'].map((label, i) => ({
      edit: 'addFrame' as const,
      label,
      x: i * 250,
      y: -10,
      width: 230,
      height: 105,
      clip: true,
    }))
    const command = { action, step: 'set', session, sequence: 1, revision: 0, edits } as const
    const ask = (command: Input) => writer.act('session', { id, command, changeId: owner.changeId() })
    const set = good(writer.prepare('session', { id, command, changeId: owner.changeId() }))
    const privateResult = good(await set.send())
    const screen = (reply: typeof privateResult) => boardScreen.parse(reply.screen)
    record('private batch', edits, screen(privateResult).edits)
    record('retry private batch', 2, good(await set.send()).sequence)
    refusal(
      'peer agent',
      'not_allowed',
      await peer.act('session', { id, command: inspect, changeId: owner.changeId() }),
    )
    refusal(
      'same person different session',
      'not_allowed',
      await boss.send('session', { id, command: inspect, changeId: boss.changeId() }),
    )
    refusal('stale edit', 'changed_since', await ask(command))
    const step = { action, session, revision: 0 } as const
    record('undo private', [], screen(good(await ask({ ...step, step: 'undo', sequence: 2 }))).edits)
    record('redo private', edits, screen(good(await ask({ ...step, step: 'redo', sequence: 3 }))).edits)
    const labels = async () => good(await viewer.act('fetch', { id, what: 'object' })).objects?.map((x) => x.text)
    record('before reveal', [], await labels())
    const seen = good(await writer.act('fetch', { id, what: 'outline' }))
    const proposal = () => ({
      id,
      baseRevision: 0,
      changeId: owner.changeId(),
      request: seen.request,
      seen: [seen.seen],
      edits,
      exactRevision: true,
      boardReveal: { session, sequence: 4, scope: 'board' as const },
    })
    refusal('exact revision required', 'invalid', await writer.act('edit', { ...proposal(), exactRevision: false }))
    refusal('private draft', 'invalid', await writer.act('edit', { ...proposal(), draft: 'new' }))
    refusal('different content', 'invalid', await writer.act('edit', { ...proposal(), edits: [...edits].reverse() }))
    refusal(
      'stale sequence',
      'changed_since',
      await writer.act('edit', { ...proposal(), boardReveal: { session, sequence: 3, scope: 'board' } }),
    )
    const release = good(writer.prepare('edit', proposal()))
    const approval = good(await release.send())
    record(
      'agent must ask',
      ['waiting_for_approval', true, []],
      [approval.status, approval.approvalUrl !== undefined, await labels()],
    )
    good(await boss.approve(approval))
    const applied = good(await release.send())
    record('retry reveal', [1, true], [applied.revision, good(await release.send()).change === applied.change])
    record('audience', ['Review', 'Plan'], await labels())
    refusal('consumed', 'not_allowed', await ask(inspect))
    refusal('private retry after reveal', 'not_allowed', await set.send())
    const history = good(await writer.act('fetch', { id, what: 'history' }))
    record(
      'explicit audience in history',
      [true],
      history.changes?.map((c) => c.says?.includes('everyone who can read')),
    )
    const undo = good(await writer.act('undo', { of: [idIn(applied, 'change')], changeId: owner.changeId() }))
    record('public undo', [], await labels())
    good(await writer.act('undo', { of: [idIn(undo, 'change')], changeId: owner.changeId() }))
    record('public redo', ['Review', 'Plan'], await labels())
    const another = good(await ask({ ...start, revision: 3 }))
    const abandoned = { ...inspect, session: another.session }
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    writer = connect(owner.on(office))
    viewer = connect(reader.on(office))
    record('public reopen', ['Review', 'Plan'], await labels())
    refusal('ephemeral session', 'not_allowed', await ask(abandoned))
    process.stdout.write('BO33_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((o) => o.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 A02 compares private Board note batches and explicit approved reveal on the installed SDK [cap:BO-33]', async () => {
  await withInstalledClient(async (connect) =>
    expect(await compare('sdk', () => connect)).toContainEqual(['Review', 'Plan']),
  )
}, 120000)
it('T16 A02 compares private Board note batches and explicit approved reveal across HTTP and MCP [cap:BO-33]', async () => {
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
