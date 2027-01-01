import { Effect } from 'effect'
import { expect, it } from 'vitest'
import type { Recovery } from './edit-journal.ts'
import { promised } from './page-runner.ts'
import { SmallOffice } from './small-office-cases.ts'
import { pause, until } from './small-answer-cases.ts'
import { open, ready, same, shown, type } from './small-file-cases.ts'
import { SmallServer } from './small-server-cases.ts'

function sharedStore() {
  let saved: string | undefined
  const page = (): Recovery => ({
    service: 'https://office.example',
    organisation: 'o_1',
    session: 'session-1',
    generation: 'g1',
    current: () => true,
    read: () => saved,
    replace: (before, after) =>
      promised(
        Effect.map(Effect.sleep(1), () => {
          if (saved !== before) return false
          saved = after
          return true
        }),
      ),
  })
  return { page, saved: () => saved }
}

it('E05 saves what was typed in two open pages of one person once each, and says in one of them that it cannot keep it on this device [cap:DO-63]', async () => {
  const server = new SmallServer(),
    store = sharedStore()
  const first = await open(server, 'ana', { recovery: store.page() }),
    second = await open(server, 'ana', { recovery: store.page() })
  try {
    await Promise.all([ready(first), ready(second)])
    server.goAway('away')
    first.edit([{ edit: 'append', value: 5 }], 'Added 5')
    type(first, 'a', 610_091)
    await until(() => store.saved()?.includes('610091') === true, 'the first page is kept')
    second.edit([{ edit: 'append', value: 7 }], 'Added 7')
    type(second, 'b', 610_092)
    const warned = (file: typeof first) =>
      file.view().notices.some(({ message }) => message.startsWith('Local recovery is unavailable'))
    await until(() => warned(second), 'the second page warns')
    expect(warned(first)).toBe(false)
    expect(store.saved()).toContain('610091')
    expect(store.saved()).not.toContain('610092')
    server.comeBack()
    await same(server, first, second)
    expect([shown(first, 'a'), shown(first, 'b')]).toEqual([610_091, 610_092])
    const values = [...first.view().reader.values.values()]
    expect([5, 7].map((wanted) => values.filter((value) => value === wanted).length)).toEqual([1, 1])
    expect(server.changes).toHaveLength(4)
    await until(() => store.saved() === undefined, 'nothing is kept any more')
  } finally {
    first.close()
    second.close()
  }
})

it('E05 brings back once what a closed page had typed while another page stays open [cap:DO-63]', async () => {
  const server = new SmallServer(),
    store = sharedStore()
  const stays = await open(server, 'ana', { recovery: store.page() }),
    leaves = await open(server, 'ana', { recovery: store.page() })
  await Promise.all([ready(stays), ready(leaves)])
  server.goAway('away')
  leaves.edit([{ edit: 'append', value: 5 }], 'Added 5')
  await until(() => store.saved() !== undefined, 'the page has kept it')
  leaves.close()
  server.comeBack()
  const back = await open(server, 'ana', { recovery: store.page() })
  try {
    await ready(back)
    await same(server, stays, back)
    expect(server.changes).toHaveLength(1)
    expect([...stays.view().reader.values.values()].filter((value) => value === 5)).toHaveLength(1)
    await until(() => store.saved() === undefined, 'nothing is kept any more')
  } finally {
    stays.close()
    back.close()
  }
})

it('R02 lets the browser ask before a page with unsaved changes is left, and only then', async () => {
  const small = new SmallOffice()
  small.connection.wake()
  const asks = (): boolean => !window.dispatchEvent(new Event('beforeunload', { cancelable: true }))
  await small.opened('a_1')
  expect(asks()).toBe(false)
  small.server.goAway('away')
  small.type('a_1', 'a', 91)
  expect(asks()).toBe(true)
  small.connection.rest()
  await pause(1_600)
  expect(asks()).toBe(true)
  small.server.comeBack()
  await until(() => !asks(), 'everything is saved')
  expect(small.server.text).toContain('91')
  expect(small.server.changes).toHaveLength(1)
})
