import { isRefusal } from '@office/core'
import { openSnapshot, read, readOffice, searchEntries } from '@office/deck'
import { at, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { oldFile } from './ppt-file.ts'

type Node = Element['children'][number]
function searchesOf(shapes: readonly Node[]): () => number {
  let searches = 0
  Object.defineProperty(shapes, 'filter', {
    value: (keep: (node: Node) => boolean): readonly Node[] => {
      searches++
      return Array.from(shapes).filter(keep)
    },
  })
  return () => searches
}
it('D08 P04 reads, lists and finds the words of a slide with 4,000 shapes in seconds [cap:SL-55]', () => {
  const words = { type: 4, words: 'Note' },
    boxes = Array.from({ length: 4_000 }, () => ({ kind: 202, place: [0, 0, 99, 99] as const, text: words })),
    arrived = readOffice(oldFile({ slides: [{ boxes }] }), 'Crowded.ppt')
  if (isRefusal(arrived)) throw new Error(arrived.message)
  const deck = openSnapshot(arrived.snapshot),
    shapes = at(deck.tree(deck.slides[0]?.path ?? ''), 'p:cSld', 'p:spTree')?.children
  if (shapes === undefined) throw new Error('The deck has no slide')
  const searches = searchesOf(shapes)
  const started = performance.now(),
    found = searchEntries(deck),
    listed = read(deck, { what: 'outline', place: 'Slide 1', role: 'viewer', after: undefined, limit: 10 }),
    content = read(deck, { what: 'content', place: 'Slide 1', role: 'viewer', after: undefined, limit: 4_000 })
  const seconds = (performance.now() - started) / 1_000
  expect(searches()).toBeLessThan(100)
  expect(seconds).toBeLessThan(10)
  expect(found).toHaveLength(4_000)
  expect(new Set(found.map((entry) => entry.shownAt)).size).toBe(4_000)
  expect(listed).not.toHaveProperty('refused')
  if (isRefusal(content)) throw new Error(content.message)
  expect(content.text).toHaveLength(4_000)
  expect(new Set(content.marks.values()).size).toBe(content.marks.size)
}, 300_000)
