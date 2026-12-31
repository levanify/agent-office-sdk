import { Effect } from 'effect'
import { NeedsRoom } from './signals.ts'
import { isRefusal } from '@office/core'
import { beforeAll, beforeEach, describe, expect, it } from 'vitest'
import { joinedTypes } from '../deploy/joined-types.ts'
import { shareFor } from '../deploy/memory.ts'
import { secondsFor } from '../deploy/worker-memory.ts'
import { weightOf } from './file-weight.ts'
import { HeldFile } from './held.ts'
import type { Served } from './open-file.ts'
import { OpenFiles } from './open-files.ts'

describe('the memory of the files that are open', () => {
  let type: Served, open: OpenFiles, used: number, now: number, pauses: number, afterPause: () => void
  const shown = new Set<string>()
  beforeAll(async () => {
    const found = (await Effect.runPromise(joinedTypes(new URL('../../../draw/fonts/', import.meta.url)))).find(
      (t) => t.name === 'document',
    )
    if (found === undefined) throw new Error('There are no documents here')
    type = found
  })
  beforeEach(() => {
    used = 0
    now = 0
    pauses = 0
    afterPause = () => undefined
    shown.clear()
    open = new OpenFiles(
      {
        budget: 400e6,
        ceiling: 500e6,
        largest: 250e6,
        server: 1024 ** 3,
        neededFor: (weight) => ({ server: weight * 10, workers: undefined }),
        now: () => now,
        used: () => used,
        others: () => Effect.void,
        pause: () =>
          Effect.sync(() => {
            pauses++
            afterPause()
          }),
      },
      (name) => shown.has(name),
    )
  })
  const opens = (organisation: string, artifact: string, weight: number, at: number): string => {
    const admitted = open.admit({ organisation, artifact, branch: 'main' }, weight)
    if (admitted instanceof NeedsRoom) return 'no room yet'
    if (isRefusal(admitted)) return admitted.refused
    const held = new HeldFile({ organisation, artifact, branch: 'main' }, type.open(type.empty('T')), 0, weight)
    held.use(at)
    admitted.holds(held)
    open.keep(held)
    admitted.leaves()
    return open.names().join(' ')
  }

  it('T06 lets go of the file that nobody has used for the longest time [cap:WORK-H1]', () => {
    expect(opens('o', 'a', 100e6, 1)).toBe('o/a/main')
    expect(opens('o', 'b', 100e6, 3)).toBe('o/a/main o/b/main')
    expect(opens('o', 'c', 100e6, 2)).toBe('o/a/main o/b/main o/c/main')
    expect(opens('o', 'd', 100e6, 4)).toBe('o/b/main o/c/main o/d/main')
    expect(opens('o', 'e', 100e6, 5)).toBe('o/b/main o/d/main o/e/main')
  })
  it('T06 asks to try again when every file is in use, and opens the next one after somebody leaves [cap:WORK-H1]', () => {
    for (const artifact of ['a', 'b', 'c']) {
      shown.add(`o/${artifact}/main`)
      opens('o', artifact, 100e6, 1)
    }
    expect(opens('o', 'd', 100e6, 2)).toBe('again')
    shown.delete('o/b/main')
    expect(opens('o', 'd', 100e6, 2)).toBe('o/a/main o/c/main o/d/main')
  })
  it('T06 P03 keeps a quarter for other organisations and lets go of files of the largest one first [cap:WORK-H1]', () => {
    for (const artifact of ['a', 'b', 'c']) opens('o', artifact, 100e6, 5)
    expect(opens('p', 'a', 60e6, 1)).toBe('o/a/main o/b/main o/c/main p/a/main')
    expect(opens('p', 'b', 100e6, 2)).toBe('o/b/main o/c/main p/a/main p/b/main')
  })
  it('T06 closes a file when it lets go of it, so that nobody can read or save an empty one by mistake [cap:WORK-H1]', () => {
    opens('o', 'a', 100e6, 1)
    const held = open.get('o/a/main')
    expect(held?.file.save().length).toBeGreaterThan(0)
    open.letGo(2)
    expect(open.names()).toEqual([])
    expect(() => held?.file.save()).toThrow(Error)
  })
  it('T06 never closes a file that a request still uses, even if nobody shows it [cap:WORK-H1]', () => {
    opens('o', 'a', 100e6, 1)
    const held = open.get('o/a/main')
    held?.enters()
    held?.enters()
    held?.leaves()
    open.letGo(2)
    expect(open.names()).toEqual(['o/a/main'])
    held?.leaves()
    open.letGo(2)
    expect(open.names()).toEqual([])
  })
  it('T06 opens nothing while the memory of a file that was let go is still in use [cap:WORK-H1]', async () => {
    used = 450e6
    expect(opens('o', 'a', 100e6, 1)).toBe('no room yet')
    afterPause = () => {
      if (pauses === 3) used = 200e6
    }
    expect(await Effect.runPromise(open.room(100e6))).toBe(true)
    expect(pauses).toBe(3)
    expect(opens('o', 'a', 100e6, 1)).toBe('o/a/main')
  })
  it('T06 leaves room for what a file needs only while it is being opened [cap:WORK-H1]', () => {
    used = 306e6
    expect(opens('o', 'a', 100e6, 1)).toBe('no room yet')
    used = 304e6
    expect(opens('o', 'a', 100e6, 1)).toBe('o/a/main')
  })
  it('T06 stops waiting for memory that never comes free, and lets go of one more file for the next try [cap:WORK-H1]', async () => {
    opens('o', 'a', 100e6, 1)
    opens('o', 'b', 100e6, 2)
    used = 450e6
    expect(await Effect.runPromise(open.room(100e6))).toBe(false)
    expect(pauses).toBe(100)
    expect(open.names()).toEqual(['o/b/main'])
    shown.add('o/b/main')
    expect(await Effect.runPromise(open.room(100e6))).toBe(false)
    expect(open.names()).toEqual(['o/b/main'])
  })
  it('T06 says after a minute that the server is too busy for this file, and starts again when it was opened [cap:WORK-H1]', () => {
    const asks = (artifact: string): string => {
      const admitted = open.admit({ organisation: 'o', artifact, branch: 'main' }, 100e6)
      if (!(admitted instanceof NeedsRoom)) return 'opened'
      expect(admitted.refusal.refused).toBe('again')
      return `${admitted.refusal.message.slice(0, 40)} ${admitted.refusal.tryAgainIn}`
    }
    used = 450e6
    expect(asks('a')).toBe('This server has not enough free memory f 60')
    now = 59_000
    expect(asks('a')).toBe('This server has not enough free memory f 60')
    now = 61_000
    expect(asks('a')).toBe('This server is too busy for a file of th 120')
    expect(asks('b')).toBe('This server has not enough free memory f 60')
    used = 0
    expect(asks('a')).toBe('opened')
    used = 450e6
    expect(asks('a')).toBe('This server has not enough free memory f 60')
    now = 500_000
    expect(asks('b')).toBe('This server has not enough free memory f 60')
  })
  it('T06 P03 opens a file of another organisation although one organisation has grown over its share [cap:WORK-H1]', () => {
    shown.add('o/a/main')
    opens('o', 'a', 100e6, 1)
    open.get('o/a/main')?.weighed(390e6, 0)
    expect(opens('p', 'a', 90e6, 1)).toBe('o/a/main p/a/main')
    expect(opens('p', 'b', 90e6, 2)).toBe('o/a/main p/b/main')
    shown.add('p/b/main')
    expect(opens('p', 'c', 90e6, 3)).toBe('again')
  })
  it('T06 refuses a file that can never fit [cap:WORK-H1]', () => {
    expect(opens('o', 'a', 100e6, 1)).toBe('o/a/main')
    expect(opens('o', 'b', 251e6, 1)).toBe('too_large')
    expect(open.names()).toEqual(['o/a/main'])
  })
  it('T06 counts a file from the moment that it is asked for, and forgets it when that failed [cap:WORK-H1]', () => {
    const first = open.admit({ organisation: 'o', artifact: 'a', branch: 'main' }, 200e6)
    if (first instanceof NeedsRoom || isRefusal(first)) throw new Error('There was no room for the first file')
    expect(opens('o', 'b', 200e6, 1)).toBe('again')
    first.leaves()
    expect(opens('o', 'b', 200e6, 1)).toBe('o/b/main')
  })
  it('T06 lets go of unused files when open ones have grown [cap:WORK-H1]', () => {
    opens('o', 'a', 100e6, 1)
    opens('o', 'b', 100e6, 2)
    open.get('o/b/main')?.weighed(350e6, 0)
    open.fit()
    expect(open.names()).toEqual(['o/b/main'])
  })
  it('T06 weighs what a snapshot becomes when it is open and not how well it is packed [cap:WORK-H1]', () => {
    const plain = type.empty('T')
    expect(weightOf(plain)).toBeGreaterThan(plain.length)
    expect(weightOf(new Uint8Array(1_000))).toBe(20_000)
  })
  it.each([
    ['2000000000', 8e9, 0.7e9, 1.8e9, 0.71e9 / 1.95],
    ['4000000000', 8e9, 1.4e9, 3.6e9, 696.32e6],
    ['max', 2e9, 0.46e9, 1.2e9, 0.398e9 / 1.95],
    ['max', 8e9, 1.84e9, 4.8e9, 696.32e6],
    [undefined, 8e9, 1.84e9, 4.8e9, 696.32e6],
    ['9223372036854771712', 8e9, 1.84e9, 4.8e9, 696.32e6],
  ])('T06 takes its budget from the limit of the container, %s', (limit, computer, budget, ceiling, largest) => {
    const share = shareFor(limit, computer)
    expect(share.budget).toBeCloseTo(budget)
    expect(share.ceiling).toBeCloseTo(ceiling)
    expect(share.largest).toBeCloseTo(largest)
    expect(share.neededFor(share.largest).server).toBeLessThanOrEqual(share.server * 1.000001)
    expect(share.neededFor(share.largest).workers).toBeUndefined()
  })
  it('T06 leaves room for the largest file beside all that may be open, also when nothing of it is free yet [cap:WORK-H1]', () => {
    for (const gigabytes of [4, 8, 16]) {
      const { budget, ceiling, largest } = shareFor(String(gigabytes * 1024 ** 3), 64e9),
        heldInMemory = budget * 1.2 + 250e6
      expect(heldInMemory + largest * 1.95).toBeLessThanOrEqual(ceiling * 1.000001)
    }
  })
  it('T06 names the memory that a file needs, for the server and for the workers that write it [cap:WORK-H1]', () => {
    const share = shareFor('2000000000', 8e9)
    expect(share.neededFor(share.largest).server).toBeCloseTo(2e9)
    expect(share.neededFor(600e6).server).toBeGreaterThan(2e9)
    expect(share.neededFor(600e6).workers).toBeUndefined()
    expect(share.neededFor(900e6).workers).toBe(3_072)
  })
  it('T06 takes larger files when its workers get more memory, and never more than the server has room for [cap:WORK-H1]', () => {
    const largest = (gigabytes: number, megabytes: number): number =>
      shareFor(String(gigabytes * 1024 ** 3), 64e9, megabytes).largest
    expect(largest(16, 4_096)).toBeCloseTo(largest(16, 2_048) * 2)
    expect(largest(4, 8_192)).toBeLessThan(largest(16, 4_096))
    const share = shareFor(String(16 * 1024 ** 3), 64e9, 4_096)
    expect(share.neededFor(1_250e6).workers).toBeUndefined()
    expect(share.neededFor(1_900e6).workers).toBe(6_144)
  })
})
describe('what a file worker may use', () => {
  it('T06 gives a worker with more memory more time, up to ten minutes', () => {
    expect([2_048, 4_096, 8_192, 16_384].map(secondsFor)).toEqual([120, 240, 480, 600])
  })
})
