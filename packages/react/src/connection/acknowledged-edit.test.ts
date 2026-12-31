import { afterEach, beforeEach, it, expect, vi } from 'vitest'
import { open, shown } from './small-file-cases.ts'
import { SmallServer } from './small-server-cases.ts'
import { promised } from './page-runner.ts'

beforeEach(() => {
  vi.useFakeTimers()
})
afterEach(() => {
  vi.useRealTimers()
})

const advance = async (ms: number) => {
  await vi.advanceTimersByTimeAsync(ms)
}
async function trial() {
  let lost = false
  const server = new SmallServer(
    () => 1,
    () => lost,
  )
  const opening = open(server, 'alex')
  await advance(100)
  const file = await opening
  await advance(100)
  expect(file.view().connected).toBe(true)
  const request = () => file.edit([{ edit: 'quote', key: 'q', from: 'a_2' }], 'Linked a number')
  const drop = async () => {
    lost = true
    expect(request()).toBeUndefined()
    await advance(100)
    lost = false
    expect(server.changes.length).toBe(1)
  }
  const state = () => [file.view().waiting, file.view().revision, shown(file, 'q'), server.changes.length]
  return { server, file, request, drop, state }
}
it('E01 keeps a completed HTTP edit pending until the live change reaches the reader [cap:WORK-L1] [cap:PD-08]', async () => {
  const { file, server, drop, state } = await trial()
  try {
    await drop()
    expect(state()).toEqual([1, 0, undefined, 1])
    const finished = promised(file.finish)
    server.hiccup()
    await advance(100)
    expect(state()).toEqual([0, 1, 77, 1])
    expect(await finished).toMatchObject({ done: true })
  } finally {
    file.close()
  }
})
it('E01 recovers a lost server edit notification on a silent connection without writing twice [cap:WORK-L1] [cap:PD-09]', async () => {
  const { file, drop, state } = await trial()
  try {
    await drop()
    await advance(15000)
    expect(state()).toEqual([0, 1, 77, 1])
    expect(file.view().connected).toBe(true)
  } finally {
    file.close()
  }
})
it('E01 accepts a replacement snapshot after an acknowledged change and reconnect [cap:WORK-L1] [cap:PD-10]', async () => {
  const { file, server, drop, state } = await trial()
  try {
    await drop()
    server.forgetOld()
    server.goAway('away')
    await advance(100)
    expect(state()).toEqual([1, 0, undefined, 1])
    server.comeBack()
    await advance(2000)
    expect(state()).toEqual([0, 1, 77, 1])
    expect(file.view().connected).toBe(true)
  } finally {
    file.close()
  }
})
it('E05 clears a refused HTTP edit without expecting a new revision [cap:WORK-L1] [cap:PD-08]', async () => {
  const { file, server, request, state } = await trial()
  try {
    server.answerOnly([409, 'changed_since'])
    request()
    await advance(15000)
    expect(state()).toEqual([0, 0, undefined, 0])
    expect(file.view().notices).toHaveLength(1)
  } finally {
    file.close()
  }
})
it('E01 cancels a pending confirmation on close without reconnecting or resending [cap:WORK-L1] [cap:PD-09]', async () => {
  const { file, server, drop } = await trial()
  await drop()
  const finished = promised(file.finish)
  file.close()
  expect(await finished).toMatchObject({ done: false })
  await advance(15000)
  expect([server.lines, server.changes.length]).toEqual([0, 1])
})
