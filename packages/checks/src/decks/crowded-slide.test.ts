import { isRefusal } from '@office/core'
import { openSnapshot, read, readOffice, searchEntries } from '@office/deck'
import { expect, it } from 'vitest'
import { oldFile } from './ppt-file.ts'

it('D08 P04 reads, lists and finds the words of a slide with 4,000 shapes in seconds [cap:SL-55]', () => {
  const words = { type: 4, words: 'Note' },
    boxes = Array.from({ length: 4_000 }, () => ({ kind: 202, place: [0, 0, 99, 99] as const, text: words })),
    arrived = readOffice(oldFile({ slides: [{ boxes }] }), 'Crowded.ppt')
  if (isRefusal(arrived)) throw new Error(arrived.message)
  const deck = openSnapshot(arrived.snapshot),
    started = performance.now(),
    found = searchEntries(deck),
    listed = read(deck, { what: 'outline', place: 'Slide 1', role: 'viewer', after: undefined, limit: 10 }),
    content = read(deck, { what: 'content', place: 'Slide 1', role: 'viewer', after: undefined, limit: 4_000 })
  expect(performance.now() - started).toBeLessThan(10_000)
  expect(found).toHaveLength(4_000)
  expect(new Set(found.map((entry) => entry.shownAt)).size).toBe(4_000)
  expect(listed).not.toHaveProperty('refused')
  if (isRefusal(content)) throw new Error(content.message)
  expect(content.text).toHaveLength(4_000)
  expect(new Set(content.marks.values()).size).toBe(content.marks.size)
}, 300_000)
