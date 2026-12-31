import { expect, it, vi } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, idIn, joins } from './test-office.ts'

it('D12 T16 C05 requires a presenter, scopes control to the consenting user, and confirms commands once on both transports', async () => {
  const files = await openFiles(),
    { boss, acme, origin } = files
  try {
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Show', in: acme.shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Title Only', title: 'First', where: 'end' },
      { edit: 'addSlide', layout: 'Title Only', title: 'Second', where: 'end' },
    ])
    const agent = await agentOf(boss),
      mcp = overMcp(agent, origin),
      http = overHttp(agent, origin).caller
    const other = overMcp(await agentOf(await joins(files.office, acme, 'peer', 'editor')), origin),
      reader = await agentOf(boss, true)
    const names = async (key: string) =>
      Schema.decodeUnknownSync(
        Schema.Struct({ result: Schema.Struct({ tools: Schema.Array(Schema.Struct({ name: Schema.String })) }) }),
      )((await askMcp(origin, key, 'tools/list')).json).result.tools.map((t) => t.name)
    expect(await names(agent.key)).toContain('session')
    expect(await names(reader.key)).not.toContain('session')
    await mcp.edit(id, [{ edit: 'setSlide', slide: 'Slide 1', advanceMs: 2750, transition: 'fade' }])
    expect(JSON.stringify(await http.do('fetch', { id, what: 'outline' }))).toContain('advance after 2750 ms')
    await http.edit(id, [{ edit: 'setSlide', slide: 'Slide 1', advanceMs: null }])
    expect(JSON.stringify(await mcp.do('fetch', { id, what: 'outline' }))).not.toContain('advance after')
    const inspect = { id, command: { action: 'inspect' } },
      screen = { slide: 'first', black: false, next: 'second' }
    const start = { id, command: { action: 'start', allowControl: true, screen } }
    expect(await mcp.send('session', { ...inspect, changeId: mcp.changeId() })).toHaveProperty('refused', 'not_allowed')
    expect(await http.send('session', { ...start, changeId: http.changeId() })).toHaveProperty('refused', 'not_allowed')
    const active = await boss.do('session', start),
      session = idIn(active, 'session')
    expect(await http.do('session', inspect)).toMatchObject({ session, sequence: 1, screen, status: 'active' })
    expect(await other.send('session', { ...inspect, changeId: other.changeId() })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    const command = { action: 'send', session, sequence: 1, control: { action: 'next' } },
      changeId = http.changeId()
    const sent = await http.do('session', { id, command, changeId })
    expect(sent).toMatchObject({ session, status: 'waiting', sequence: 2 })
    expect(await mcp.do('session', { id, command, changeId })).toMatchObject({ status: 'waiting', sequence: 2 })
    expect(await mcp.send('session', { id, command, changeId: mcp.changeId() })).toHaveProperty(
      'refused',
      'changed_since',
    )
    expect(await boss.do('fetch', { what: 'presentation', id, place: session })).toMatchObject({
      presentation: { session, sequence: 2, pending: { action: 'next' } },
    })
    expect(await other.send('fetch', { what: 'presentation', id })).toHaveProperty('refused')
    expect(await boss.do('session', inspect)).toMatchObject({ sequence: 2, pending: { action: 'next' } })
    const report = { action: 'report', sequence: 2, session, screen: { slide: 'second', black: false } }
    expect(await mcp.send('session', { id, command: report, changeId: mcp.changeId() })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    await boss.do('session', { id, command: report })
    expect(await mcp.do('session', inspect)).toMatchObject({
      status: 'active',
      sequence: 3,
      screen: { slide: 'second' },
    })
    const stroke = {
      action: 'ink',
      points: [
        { x: 0.15, y: 0.25 },
        { x: 0.5, y: 0.4 },
      ],
    }
    const drawn = await mcp.do('session', { id, command: { ...command, sequence: 3, control: stroke } })
    expect(drawn).toMatchObject({ status: 'waiting', pending: { action: 'ink' } })
    expect(drawn).not.toHaveProperty('pending.points')
    expect(await http.do('fetch', { id, what: 'presentation', place: session })).toMatchObject({
      presentation: { pending: stroke },
    })
    await boss.do('session', { id, command: { ...report, sequence: 4 } })
    expect(
      await http.send('session', {
        id,
        command: { ...command, sequence: 5, control: { action: 'laser', x: 2, y: 0 } },
        changeId: http.changeId(),
      }),
    ).toHaveProperty('refused', 'invalid')
    const raced = await Promise.all(
      [http, mcp].map((who) =>
        who.send('session', {
          id,
          command: { ...command, sequence: 5, control: { action: 'black' } },
          changeId: who.changeId(),
        }),
      ),
    )
    expect(raced.filter((reply) => 'refused' in reply)).toHaveLength(1)
    expect(await boss.do('session', { id, command: { action: 'close', session } })).toMatchObject({ status: 'closed' })
    expect(await http.send('session', { ...inspect, changeId: http.changeId() })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    const restarted = await boss.do('session', start)
    expect(restarted).not.toHaveProperty('session', session)
    expect(await mcp.send('session', { id, command, changeId: mcp.changeId() })).toHaveProperty(
      'refused',
      'changed_since',
    )
    const play = { ...command, session: idIn(restarted, 'session'), control: { action: 'play' } }
    expect(await mcp.do('session', { id, command: play })).toMatchObject({ pending: { action: 'play' } })
    const renewed = await boss.do('session', {
      id,
      command: { ...report, session: play.session, screen: { ...screen, playback: 'playing' } },
    })
    expect(await http.do('session', inspect)).toMatchObject({ screen: { playback: 'playing' } })
    const expires = Date.parse(idIn(renewed, 'expires'))
    vi.useFakeTimers({ toFake: ['Date'] })
    try {
      vi.setSystemTime(expires + 1)
      expect(await http.send('session', { ...inspect, changeId: http.changeId() })).toHaveProperty(
        'refused',
        'not_allowed',
      )
      expect(await boss.send('fetch', { what: 'presentation', id })).toHaveProperty('refused', 'not_allowed')
    } finally {
      vi.useRealTimers()
    }
    expect(await boss.do('fetch', { id })).toHaveProperty('revision', 3)
  } finally {
    await files.close()
  }
}, 120_000)
