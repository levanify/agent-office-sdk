import { Result } from 'effect'
import { readFile } from 'node:fs/promises'
import { readAs, actions, isRefusal, type SlideOutput } from '@office/core'
import { pages, type DeckReader } from '@office/deck'
import { loadFonts, type Instruction, type PageDrawing } from '@office/draw'
import { expect, it } from 'vitest'
import { reopened, TryDeck } from './try-deck.ts'

const fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
const asked = (layout: string) =>
  Result.isSuccess(readAs(actions.download.input, { id: 'a_1', format: 'pdf', slides: { layout } }))
function printed(deck: DeckReader, layout: SlideOutput['layout']): readonly PageDrawing[] {
  const all = pages(deck, undefined, fonts, { layout })
  if (isRefusal(all)) throw new Error(all.message)
  return Array.from({ length: all.count }, (_, i) => all.page(i)).filter((page) => page !== undefined)
}
function plain(count: number): TryDeck {
  const file = new TryDeck(undefined)
  file.does(
    ...Array.from({ length: count }, (_, i) => ({
      edit: 'addSlide' as const,
      layout: 'Title Only',
      where: 'end' as const,
      title: `Part ${i + 1}`,
    })),
  )
  return file
}
const corner = (item: Instruction): readonly (readonly number[])[] =>
  item.kind === 'group' ? [[Math.round(item.matrix[4]), Math.round(item.matrix[5])]] : []
const corners = (page: PageDrawing | undefined) => (page?.instructions ?? []).flatMap(corner)
const ruled = (page: PageDrawing | undefined) =>
  (page?.instructions ?? []).flatMap((item) =>
    item.kind === 'path' && item.stroke !== undefined
      ? Array.from(item.path.matchAll(/(-?[\d.]+)[ ,](-?[\d.]+)/g), ([, x, y]) => ({ x: Number(x), y: Number(y) }))
      : [],
  )

it('R01 prints three slides to a page, each beside lines to write on [cap:SL-61]', () => {
  expect(asked('handouts3')).toBe(true)
  const [first, last, ...more] = printed(plain(5).deck, 'handouts3'),
    slides = corners(first)
  expect(more).toEqual([])
  expect(slides).toHaveLength(3)
  expect(new Set(slides.map(([x]) => x)).size).toBe(1)
  for (const [i, [x = 0, y = 0]] of slides.entries()) {
    const beside = ruled(first).filter((p) => p.y >= y && p.y < (slides[i + 1]?.[1] ?? 756))
    expect(beside.length).toBeGreaterThanOrEqual(10)
    expect(Math.min(...beside.map((p) => p.x))).toBeGreaterThan(x + 250)
    expect(Math.max(...beside.map((p) => p.x))).toBeLessThanOrEqual(612 - 36)
  }
  expect(corners(last)).toHaveLength(2)
  expect(ruled(last)).toHaveLength((ruled(first).length / 3) * 2)
})
it('R01 prints nine slides to a page in rows of three, in their order [cap:SL-61]', () => {
  expect(asked('handouts9')).toBe(true)
  const sheets = printed(plain(10).deck, 'handouts9'),
    places = corners(sheets[0])
  expect(sheets.map((page) => corners(page).length)).toEqual([9, 1])
  expect(places).toEqual([...places].sort(([ax = 0, ay = 0], [bx = 0, by = 0]) => (ay === by ? ax - bx : ay - by)))
  expect(new Set(places.map(([x]) => x)).size).toBe(3)
  expect(new Set(places.map(([, y]) => y)).size).toBe(3)
  expect(ruled(sheets[0])).toEqual([])
})
it('R01 keeps three or nine slides to a page in the handout master, also after undo and reopening [cap:SL-62]', () => {
  const file = plain(9),
    sheets = (deck: DeckReader) => printed(deck, 'handouts').map((page) => corners(page).length)
  const set = (slots: 3 | 9) => file.tries({ edit: 'setPrintMaster', kind: 'handout', slots })
  const three = set(3)
  expect(isRefusal(three) ? three.message : 'set').toBe('set')
  expect(sheets(reopened(file.deck))).toEqual([3, 3, 3])
  const nine = set(9)
  if (isRefusal(nine)) throw new Error(nine.message)
  expect(sheets(reopened(file.deck))).toEqual([9])
  file.shared.takeBack(nine)
  expect(sheets(reopened(file.deck))).toEqual([3, 3, 3])
})
