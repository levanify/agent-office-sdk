import { expect, it } from 'vitest'
import { type Recovery } from './edit-journal.ts'
import { open, ready, same, shown, type } from './small-file-cases.ts'
import { SmallServer } from './small-server-cases.ts'
function storage() {
  let saved: string | undefined
  const recovery: Recovery = {
    service: 'https://office.example',
    organisation: 'o_1',
    session: 'session-1',
    generation: 'g1',
    current: () => true,
    read: () => saved,
    replace: (before, after) => {
      if (saved !== before) return false
      saved = after
      return true
    },
  }
  return recovery
}
async function offline(server: SmallServer, recovery: Recovery) {
  const file = await open(server, 'ana', { recovery })
  try {
    await ready(file)
    server.goAway('away')
    type(file, 'a', 91)
    expect(file.view().waiting).toBe(1)
  } finally {
    file.close()
    server.comeBack()
  }
}
it('E05 retrieves a committed insertion by its original ID after losing the acknowledgement [cap:SH-67] [cap:DO-63]', async () => {
  const server = new SmallServer(),
    recovery = storage()
  const first = await open(server, 'ana', { recovery })
  await ready(first)
  first.edit([{ edit: 'append', value: 51 }], 'Added 51')
  const sent = recovery.read()
  expect(sent).toBeDefined()
  await same(server, first)
  first.close()
  expect(server.changes).toHaveLength(1)
  expect(recovery.replace(undefined, sent)).toBe(true)
  const next = await open(server, 'ana', { recovery })
  try {
    await ready(next)
    await same(server, next)
    expect(next.view().toAsk).toEqual([])
    expect(recovery.read()).toBeUndefined()
    expect(server.changes).toHaveLength(1)
    expect(next.view().canUndo).toBe(true)
    await next.undo()
    await same(server, next)
    expect([...next.view().reader.values.values()]).not.toContain(51)
  } finally {
    next.close()
  }
})
it('P03 stops replay when the current session ends during an outage [cap:SH-67] [cap:DO-63]', async () => {
  const server = new SmallServer()
  let active = true
  const recovery = { ...storage(), current: () => active }
  const file = await open(server, 'ana', { recovery })
  try {
    await ready(file)
    server.goAway('away')
    type(file, 'a', 77)
    expect(recovery.read()).toBeDefined()
    active = false
    server.comeBack()
    file.refresh()
    await ready(file)
    await same(server, file)
    expect(server.changes).toHaveLength(0)
    expect(shown(file, 'a')).toBe(1)
    expect(file.view().toAsk).toEqual([])
  } finally {
    file.close()
  }
})
it('P03 leaves another session and role journal untouched on reopen [cap:SH-67] [cap:DO-63]', async () => {
  const server = new SmallServer(),
    recovery = storage()
  await offline(server, recovery)
  const saved = recovery.read()
  for (const changes of [
    { session: 'different' },
    { service: 'https://other.example' },
    { generation: 'g2' },
    { organisation: 'o_2' },
    { current: () => false },
  ]) {
    const file = await open(server, 'ana', { recovery: { ...recovery, ...changes } })
    await ready(file)
    await same(server, file)
    expect(shown(file, 'a')).toBe(1)
    expect(file.view().toAsk).toEqual([])
    expect(recovery.read()).toBe(saved)
    file.close()
  }
  const other = await open(server, 'ben', { recovery })
  await ready(other)
  await same(server, other)
  expect(shown(other, 'a')).toBe(1)
  other.close()
  server.become('viewer')
  const reader = await open(server, 'ana', { recovery })
  await ready(reader)
  expect(shown(reader, 'a')).toBe(1)
  reader.close()
  expect(server.changes).toHaveLength(0)
  expect(recovery.read()).toBe(saved)
})
it('E03 forgets only explicitly discarded review items and reports a failed local store [cap:SH-67] [cap:DO-63]', async () => {
  const server = new SmallServer(),
    recovery = storage()
  await offline(server, recovery)
  server.writeElsewhere('a', 4)
  const file = await open(server, 'ana', { recovery })
  await ready(file)
  await same(server, file)
  const [lost] = file.view().toAsk
  if (lost === undefined) throw new Error('Missing review')
  file.forget(String(lost.turn))
  file.close()
  expect(recovery.read()).toBeUndefined()
  const next = await open(server, 'ana', { recovery: { ...recovery, replace: () => false } })
  await ready(next)
  expect(next.view().toAsk).toEqual([])
  type(next, 'b', 12)
  expect(next.view().notices.map((n) => n.message)).toContain(
    'Local recovery is unavailable. Keep this file open until your changes are saved.',
  )
  await same(server, next)
  expect(shown(next, 'b')).toBe(12)
  next.close()
})
