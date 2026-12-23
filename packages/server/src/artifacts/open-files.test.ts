import { isRefusal } from '@office/core'
import { beforeAll, beforeEach, describe, expect, it } from 'vitest'
import { joinedTypes } from '../deploy/joined-types.ts'
import { shareFor } from '../deploy/memory.ts'
import { weightOf } from './file-weight.ts'
import { HeldFile } from './held.ts'
import type { Served } from './open-file.ts'
import { NeedsRoom, OpenFiles } from './open-files.ts'

describe('the memory of the files that are open', () => {
  let type: Served, open: OpenFiles, used: number, pauses: number, afterPause: () => void
  const shown = new Set<string>()
  beforeAll(async () => {
    const found = (await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))).find(
      (t) => t.name === 'document',
    )
    if (found === undefined) throw new Error('There are no documents here')
    type = found
  })
  beforeEach(() => {
    used = 0
    pauses = 0
    afterPause = () => undefined
    shown.clear()
    open = new OpenFiles(
      {
        budget: 400e6,
        ceiling: 500e6,
        largest: 250e6,
        used: () => used,
        pause: () => {
          pauses++
          afterPause()
          return Promise.resolve()
        },
      },
      (name) => shown.has(name),
    )
  })
  const opens = (organisation: string, artifact: string, weight: number, at: number): string => {
    const admitted = open.admit(organisation, weight)
    if (admitted instanceof NeedsRoom) return 'no room yet'
    if (isRefusal(admitted)) return admitted.refused
    const held = new HeldFile({ organisation, artifact, branch: 'main' }, type.open(type.empty('T')), 0, weight)
    held.use(at)
    admitted.holds(held)
    open.keep(held)
    admitted.leaves()
    return open.names().join(' ')
  }

  it('T06 lets go of the file that nobody has used for the longest time', () => {
    expect(opens('o', 'a', 100e6, 1)).toBe('o/a/main')
    expect(opens('o', 'b', 100e6, 3)).toBe('o/a/main o/b/main')
    expect(opens('o', 'c', 100e6, 2)).toBe('o/a/main o/b/main o/c/main')
    expect(opens('o', 'd', 100e6, 4)).toBe('o/b/main o/c/main o/d/main')
    expect(opens('o', 'e', 100e6, 5)).toBe('o/b/main o/d/main o/e/main')
  })
  it('T06 asks to try again when every file is in use, and opens the next one after somebody leaves', () => {
    for (const artifact of ['a', 'b', 'c']) {
      shown.add(`o/${artifact}/main`)
      opens('o', artifact, 100e6, 1)
    }
    expect(opens('o', 'd', 100e6, 2)).toBe('again')
    shown.delete('o/b/main')
    expect(opens('o', 'd', 100e6, 2)).toBe('o/a/main o/c/main o/d/main')
  })
  it('T06 P03 keeps a quarter for other organisations and lets go of files of the largest one first', () => {
    for (const artifact of ['a', 'b', 'c']) opens('o', artifact, 100e6, 5)
    expect(opens('p', 'a', 60e6, 1)).toBe('o/a/main o/b/main o/c/main p/a/main')
    expect(opens('p', 'b', 100e6, 2)).toBe('o/b/main o/c/main p/a/main p/b/main')
  })
  it('T06 closes a file when it lets go of it, so that nobody can read or save an empty one by mistake', () => {
    opens('o', 'a', 100e6, 1)
    const held = open.get('o/a/main')
    expect(held?.file.save().length).toBeGreaterThan(0)
    open.letGo(2)
    expect(open.names()).toEqual([])
    expect(() => held?.file.save()).toThrow('This file is closed')
  })
  it('T06 never closes a file that a request still uses, even if nobody shows it', () => {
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
  it('T06 opens nothing while the memory of a file that was let go is still in use', async () => {
    used = 450e6
    expect(opens('o', 'a', 100e6, 1)).toBe('no room yet')
    afterPause = () => {
      if (pauses === 3) used = 300e6
    }
    expect(await open.room(100e6)).toBe(true)
    expect(pauses).toBe(3)
    expect(opens('o', 'a', 100e6, 1)).toBe('o/a/main')
  })
  it('T06 leaves room for what a file needs only while it is being opened', () => {
    used = 330e6
    expect(opens('o', 'a', 100e6, 1)).toBe('no room yet')
    used = 320e6
    expect(opens('o', 'a', 100e6, 1)).toBe('o/a/main')
  })
  it('T06 stops waiting for memory that never comes free, and lets go of one more file for the next try', async () => {
    opens('o', 'a', 100e6, 1)
    opens('o', 'b', 100e6, 2)
    used = 450e6
    expect(await open.room(100e6)).toBe(false)
    expect(pauses).toBe(100)
    expect(open.names()).toEqual(['o/b/main'])
    shown.add('o/b/main')
    expect(await open.room(100e6)).toBe(false)
    expect(open.names()).toEqual(['o/b/main'])
  })
  it('T06 P03 opens a file of another organisation although one organisation has grown over its share', () => {
    shown.add('o/a/main')
    opens('o', 'a', 100e6, 1)
    open.get('o/a/main')?.weighed(390e6, 0)
    expect(opens('p', 'a', 90e6, 1)).toBe('o/a/main p/a/main')
    expect(opens('p', 'b', 90e6, 2)).toBe('o/a/main p/b/main')
    shown.add('p/b/main')
    expect(opens('p', 'c', 90e6, 3)).toBe('again')
  })
  it('T06 refuses a file that can never fit', () => {
    expect(opens('o', 'a', 100e6, 1)).toBe('o/a/main')
    expect(opens('o', 'b', 251e6, 1)).toBe('too_large')
    expect(open.names()).toEqual(['o/a/main'])
  })
  it('T06 counts a file from the moment that it is asked for, and forgets it when that failed', () => {
    const first = open.admit('o', 200e6)
    if (first instanceof NeedsRoom || isRefusal(first)) throw new Error('There was no room for the first file')
    expect(opens('o', 'b', 200e6, 1)).toBe('again')
    first.leaves()
    expect(opens('o', 'b', 200e6, 1)).toBe('o/b/main')
  })
  it('T06 lets go of unused files when open ones have grown', () => {
    opens('o', 'a', 100e6, 1)
    opens('o', 'b', 100e6, 2)
    open.get('o/b/main')?.weighed(350e6, 0)
    open.fit()
    expect(open.names()).toEqual(['o/b/main'])
  })
  it('T06 weighs what a snapshot becomes when it is open and not how well it is packed', () => {
    const plain = type.empty('T')
    expect(weightOf(plain)).toBeGreaterThan(plain.length)
    expect(weightOf(new Uint8Array(1_000))).toBe(20_000)
  })
  it.each([
    ['4000000000', 8e9, 2.6e9, 3.6e9, 3.35e9 / 1.75],
    ['max', 8e9, 3.2e9, 4.8e9, 2.6e9],
    [undefined, 8e9, 3.2e9, 4.8e9, 2.6e9],
    ['9223372036854771712', 8e9, 3.2e9, 4.8e9, 2.6e9],
  ])('T06 takes its budget from the limit of the container, %s', (limit, computer, budget, ceiling, largest) => {
    const share = shareFor(limit, computer)
    expect(share.budget).toBeCloseTo(budget)
    expect(share.ceiling).toBeCloseTo(ceiling)
    expect(share.largest).toBeCloseTo(largest)
  })
})
