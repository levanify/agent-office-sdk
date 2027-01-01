import { expect, it, vi } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, whomOf, good, idIn } from './test-office.ts'

it('W08 T06 retires deleted folds and enforces private expiry and removal of access [cap:ACTION-SESSION] [cap:DO-14]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, origin, acme } = files
    const id = idIn(await boss.do('create', { type: 'document', title: 'Private', in: acme.shared }))
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'North', named: 'Heading 1' },
          { paragraph: 'Sales', named: 'Heading 3' },
        ],
      },
    ])
    const agent = await agentOf(mia)
    const http = overHttp(agent, origin).caller
    const peer = overMcp(await agentOf(mia), origin)
    const [parent, child] = Schema.decodeUnknownSync(Schema.Tuple([Schema.String, Schema.String]))(
      Schema.decodeUnknownSync(
        Schema.Array(Schema.Struct({ id: Schema.optional(Schema.String), depth: Schema.optional(Schema.Finite) })),
      )((await http.read(id, { what: 'outline' }))['outline'])
        .filter((h) => h.depth !== undefined)
        .map((h) => h.id),
    )
    const action = 'document.collapse'
    const start = (revision: number) => http.do('session', { id, command: { action, step: 'start', revision } })
    const opened = await start(1)
    const session = idIn(opened, 'session')
    const inspect = { action, step: 'inspect', session }
    const folded = await http.do('session', {
      id,
      command: { action, step: 'set', session, revision: 1, sequence: 1, headingId: parent, expanded: false },
    })
    expect(folded['screen']).toEqual({
      revision: 1,
      folded: [parent],
      visible: [parent],
      canUndo: true,
      canRedo: false,
    })
    expect(await peer.send('session', { id, changeId: peer.changeId(), command: inspect })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    await boss.edit(id, [{ edit: 'deleteBlocks', blocks: [parent] }])
    const remaining = await http.do('session', { id, command: inspect })
    expect(remaining['screen']).toEqual({ revision: 2, folded: [], visible: [child], canUndo: false, canRedo: false })
    vi.useFakeTimers({ toFake: ['Date'] })
    try {
      vi.setSystemTime(Date.parse(idIn(remaining, 'expires')) + 1)
      expect(await http.send('session', { id, changeId: http.changeId(), command: inspect })).toHaveProperty(
        'refused',
        'not_allowed',
      )
    } finally {
      vi.useRealTimers()
    }
    const restarted = await start(2)
    const current = { ...inspect, session: idIn(restarted, 'session') }
    expect(current.session).not.toEqual(session)
    const removal = await boss.do('share', { id: acme.shared, change: { kind: 'remove', from: whomOf(acme, 'mia') } })
    good(await boss.approve(removal))
    for (const who of [http, overMcp(agent, origin)])
      expect(await who.send('session', { id, changeId: who.changeId(), command: current })).toHaveProperty(
        'refused',
        'not_found',
      )
  } finally {
    await files.close()
  }
}, 120_000)
