import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { Axis } from './axis.ts'
import { RowKey } from './ids.ts'

const key = (n: number): RowKey => Schema.decodeUnknownSync(RowKey)(n)
const run = (first: number, count: number) => ({ first: key(first), count: key(count) })
function random(seed: number): (most: number) => number {
  let state = seed
  return (most) => {
    state = (state * 48_271) % 2_147_483_647
    return state % most
  }
}

it('S02 S03 keeps every row number right while scattered rows go and come back in any order [cap:SH-26]', () => {
  const length = 400
  for (let seed = 1; seed <= 40; seed++) {
    const pick = random(seed),
      axis = new Axis<'RowKey'>(key, [run(1, length)])
    let here = Array.from({ length }, (_, i) => i + 1),
      fresh = length + 1
    const removed: {
      readonly was: readonly number[]
      readonly runs: readonly ReturnType<typeof run>[]
      readonly before: number
    }[] = []
    for (let turn = 0; turn < 12; turn++) {
      if (removed.length > 0 && pick(3) === 0) {
        const last = removed.pop()
        if (last === undefined) throw new Error('Nothing to put back')
        axis.insert(key(last.before), last.runs)
        here = [...last.was]
      } else {
        const was = here,
          gone = new Set(here.filter((n, at) => at < here.length - 40 && n !== here.at(-1) && pick(3) === 0))
        if (gone.size === 0) continue
        const runs = [...gone].map((n) => run(n, 1)),
          lowest = here.findLastIndex((n) => gone.has(n)),
          before = here[lowest + 1]
        if (before === undefined) throw new Error('No row is left below')
        if (pick(2) === 0) runs.reverse()
        axis.remove(runs, [run(fresh, gone.size)], false)
        here = [
          ...here.filter((n) => !gone.has(n)).slice(0, -1),
          ...Array.from({ length: gone.size }, (_, i) => fresh + i),
          ...here.slice(-1),
        ]
        fresh += gone.size
        removed.push({ was, runs, before })
      }
      expect(axis.length).toBe(length)
      const rows = here.map((_, i) => axis.keyAt(i + 1))
      expect(rows).toEqual(here)
      expect(here.map((n) => axis.positionOf(key(n)))).toEqual(here.map((_, i) => i + 1))
      for (const { runs } of removed) for (const { first } of runs) expect(axis.positionOf(first)).toBeUndefined()
    }
  }
})
