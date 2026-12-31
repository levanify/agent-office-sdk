import { expect, it } from 'vitest'
import { until } from './small-answer-cases.ts'
import { open, ready, same, shown, type } from './small-file-cases.ts'
import { SmallServer } from './small-server-cases.ts'

function journal() {
  let saved: string | undefined
  const recovery = {
    service: 'https://office.example',
    organisation: 'o_1',
    session: 'session-1',
    generation: 'g1',
    current: () => true,
    read: () => saved,
    replace: (before: string | undefined, after: string | undefined) => {
      if (saved !== before) return false
      saved = after
      return true
    },
  }
  return { recovery }
}
async function interrupted(server: SmallServer, storage: ReturnType<typeof journal>) {
  const file = await open(server, 'ana', storage)
  try {
    await ready(file)
    server.goAway('away')
    type(file, 'a', 91)
    expect(file.view().waiting).toBe(1)
    expect(shown(file, 'a')).toBe(91)
  } finally {
    file.close()
    server.comeBack()
  }
}
it('E05 recovers a queued edit on a fresh connection without repeating it or losing independent work [cap:SH-67] [cap:DO-63]', async () => {
  const server = new SmallServer(),
    storage = journal()
  await interrupted(server, storage)
  const sent = storage.recovery.read()
  expect(sent).toBeDefined()
  server.writeElsewhere('b', 72)
  const next = await open(server, 'ana', storage)
  try {
    await ready(next)
    await same(server, next)
    expect([shown(next, 'a'), shown(next, 'b')]).toEqual([91, 72])
    expect(server.changes).toHaveLength(2)
    expect(sent).toContain(server.changes[1]?.changeId)
    expect(storage.recovery.read()).toBeUndefined()
  } finally {
    next.close()
  }
  const repeated = { recovery: { ...storage.recovery, read: () => sent, replace: () => true } }
  const last = await open(server, 'ana', repeated)
  try {
    await ready(last)
    await same(server, last)
    expect(server.changes).toHaveLength(2)
    expect(shown(last, 'a')).toBe(91)
    await last.undo()
    await same(server, last)
    expect([shown(last, 'a'), shown(last, 'b')]).toEqual([1, 72])
  } finally {
    last.close()
  }
})
it('E03 remembers a collision across editor restart and leaves the remote value for review [cap:SH-67] [cap:DO-63]', async () => {
  const server = new SmallServer(),
    storage = journal()
  await interrupted(server, storage)
  server.writeElsewhere('a', 72)
  const file = await open(server, 'ana', storage)
  try {
    await ready(file)
    await same(server, file)
    expect(file.view().toAsk.map((entry) => entry.says)).toEqual(['Wrote 91 in a'])
    expect(shown(file, 'a')).toBe(72)
  } finally {
    file.close()
  }
  const next = await open(server, 'ana', storage)
  try {
    await ready(next)
    expect(next.view().toAsk.map((entry) => entry.says)).toEqual(['Wrote 91 in a'])
    const [lost] = next.view().toAsk
    if (lost === undefined) throw new Error('Missing conflict')
    expect(next.typeAgain(lost)).toBeUndefined()
    await until(() => next.view().waiting === 0, 'explicit retry saved')
    expect(shown(next, 'a')).toBe(91)
    expect(server.changes).toHaveLength(2)
    expect(storage.recovery.read()).toBeUndefined()
  } finally {
    next.close()
  }
})
