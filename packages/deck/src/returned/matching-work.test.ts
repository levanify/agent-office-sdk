import { expect, test } from 'vitest'
import { matchLists, type Listed } from './matched-lists.ts'
import { wordsIn } from './saving-program.ts'

interface Thing { readonly id: number; readonly name: string; readonly text: string }
class Counted {
  #reads = 0
  get reads(): number { return this.#reads }
  readonly listed = (things: readonly Thing[]): readonly Listed[] => things.map(({ id, name, text }) => {
    const words = wordsIn(text), read = <T>(value: T): T => { this.#reads++; return value }
    return { get id() { return read(String(id)) }, get name() { return read(name) }, get kind() { return read('shape') }, get print() { return read(text) }, get words() { return read(words) }, get text() { return read(text) } }
  })
}
const thing = (i: number): Thing => ({ id: i + 2, name: `Box ${i}`, text: `Point ${i} about the ${i % 7} regions` }), renumbered = (t: Thing): Thing => ({ ...t, id: 90_000 - t.id })
const changes: Readonly<Record<string, (t: Thing, i: number) => readonly Thing[]>> = {
  'a few changed, came and went': (t, i) => (i % 50 === 3 ? [] : i % 50 === 20 ? [{ ...t, text: `${t.text} in Office` }] : i % 50 === 40 ? [t, { id: 50_000 + i, name: `Extra ${i}`, text: `Added after ${i}` }] : [t]),
  'all have other numbers and a few changed': (t, i) => [renumbered(i % 50 === 20 ? { ...t, text: `${t.text} in Office` } : t)],
  'all have other numbers and all changed a little': (t) => [renumbered({ ...t, text: `${t.text} today` })],
}
function readsFor(size: number, change: (t: Thing, i: number) => readonly Thing[], keepsIds: boolean): number {
  const counted = new Counted(), old = Array.from({ length: size }, (_, i) => thing(i))
  matchLists(counted.listed(old), counted.listed(old.flatMap(change)), keepsIds)
  return counted.reads
}
test.each(Object.entries(changes).flatMap(([what, change]) => [true, false].map((keepsIds) => ({ what, change, keepsIds }))))('F11 twice as many slides or shapes is about twice the work when $what (numbers may be trusted: $keepsIds)', ({ change, keepsIds }) => {
  expect(readsFor(1000, change, keepsIds) / readsFor(500, change, keepsIds)).toBeLessThan(2.5)
})
