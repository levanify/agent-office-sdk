import { Result } from 'effect'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { readAs, FromServer } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import { open, shown, type, type Open } from './small-file-cases.ts'
import { SmallServer } from './small-server-cases.ts'

const often = 2_000
const passes = async (milliseconds: number): Promise<void> => {
  await vi.advanceTimersByTimeAsync(milliseconds)
}
class Lines {
  #said: readonly string[] = []
  constructor(life: Lifetime, { subscribe, view }: Open, counts: () => boolean = () => true) {
    life.follow(subscribe, () => {
      const { line } = view()
      if (counts() && this.#said.at(-1) !== line) this.#said = [...this.#said, line]
    })
  }
  get said(): readonly string[] {
    return this.#said
  }
}
async function opened(server: SmallServer, name: string): Promise<Open> {
  const opening = open(server, name)
  await passes(100)
  const file = await opening
  await passes(100)
  expect(file.view().line).toBe('connected')
  return file
}

describe('a live line on which nothing more is said', () => {
  let life = new Lifetime()
  beforeEach(() => {
    vi.useFakeTimers()
    life = new Lifetime()
  })
  afterEach(() => {
    life.close()
    vi.useRealTimers()
  })

  it('E01 asks for the last change when only that one was lost, and is not connected until it has it', async () => {
    let loses = false
    const server = new SmallServer(
      () => 1,
      () => loses,
    )
    server.saysNowEvery(often)
    const file = await opened(server, 'ana')
    loses = true
    server.writeElsewhere('fresh', 5)
    await passes(100)
    loses = false
    expect(shown(file, 'fresh')).toBeUndefined()
    const all = new Lines(life, file),
      behind = new Lines(life, file, () => shown(file, 'fresh') === undefined)
    server.sayNow()
    await passes(100)
    expect([shown(file, 'fresh'), file.view().line]).toEqual([5, 'connected'])
    expect(behind.said).toEqual(['connecting'])
    expect(all.said).toEqual(['connecting', 'connected'])
    file.close()
  })
  it('E01 gives up a line that looks open and is dead, after two times in which the server said nothing', async () => {
    let dead = false
    const server = new SmallServer(
      () => 1,
      () => dead,
    )
    server.saysNowEvery(often)
    const file = await opened(server, 'ana')
    for (let i = 0; i < 5; i++) {
      await passes(often)
      server.sayNow()
    }
    await passes(100)
    expect([file.view().line, server.lines]).toEqual(['connected', 1])
    dead = true
    server.writeElsewhere('fresh', 5)
    await passes(often * 2 - 200)
    expect(file.view().line).toBe('connected')
    await passes(300)
    expect(file.view().line).not.toBe('connected')
    dead = false
    await passes(20_000 - often)
    server.sayNow()
    await passes(100)
    expect(shown(file, 'fresh')).toBe(5)
    file.close()
  })
  it('E05 still notices an edit that was never answered while the server says where it is', async () => {
    let loses = false
    const server = new SmallServer(
      () => 1,
      () => loses,
    )
    server.saysNowEvery(often)
    const file = await opened(server, 'ana')
    loses = true
    type(file, 'fresh', 5)
    await passes(100)
    loses = false
    for (let i = 0; i < 5; i++) {
      await passes(often)
      server.sayNow()
    }
    await passes(1_000)
    expect([server.changes.length, file.view().waiting, shown(file, 'fresh')]).toEqual([1, 0, 5])
    file.close()
  })
  it('E01 says that it is not connected while the whole file is loaded again', async () => {
    let loses = false
    const server = new SmallServer(
      () => 1,
      () => loses,
    )
    server.saysNowEvery(often)
    const file = await opened(server, 'ana')
    loses = true
    server.writeElsewhere('fresh', 5)
    server.forgetOld()
    await passes(100)
    loses = false
    const behind = new Lines(life, file, () => shown(file, 'fresh') === undefined)
    server.sayNow()
    await passes(200)
    expect([shown(file, 'fresh'), file.view().line]).toEqual([5, 'connected'])
    expect(behind.said).toEqual(['connecting'])
    file.close()
  })
  it('C08 keeps the line of an older server, which never says where it is', async () => {
    const server = new SmallServer(),
      file = await opened(server, 'ana'),
      lines = new Lines(life, file)
    await passes(600_000)
    expect([file.view().line, server.lines, lines.said]).toEqual(['connected', 1, []])
    file.close()
  })
  it('C07 leaves out a message that only a later server knows, and goes on', async () => {
    const server = new SmallServer(),
      file = await opened(server, 'ana'),
      lines = new Lines(life, file)
    expect(Result.isSuccess(readAs(FromServer, { kind: 'of a later server', revision: 99 }))).toBe(false)
    server.sayUnknown()
    await passes(60_000)
    server.writeElsewhere('fresh', 5)
    await passes(100)
    expect([shown(file, 'fresh'), file.view().line, lines.said, server.lines]).toEqual([
      5,
      'connected',
      ['connected'],
      1,
    ])
    file.close()
  })
})
