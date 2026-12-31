import { readFile } from 'node:fs/promises'
import { fitsNoMore } from '@office/deck'
import { loadFonts } from '@office/draw'
import { expect, it } from 'vitest'
import { TryDeck } from './try-deck.ts'

const slide = 'Slide 1'
const text = (name: string, x: number, width: number, words: string, align: string) => ({
  edit: 'addShape',
  kind: 'text',
  slide,
  name,
  position: { x, y: 150, width, height: 24 },
  text: words,
  textStyle: { size: 12 },
  paragraphStyle: { align },
})
const warned = ['Slide 1/Note Covers Slide 1/Title']
async function warningsFor(align: string) {
  const fonts = await loadFonts((f) => readFile(new URL(`../../../draw/fonts/${f}`, import.meta.url)))
  return [62, 235, 415].map((x) => {
    const f = new TryDeck()
    f.does({ edit: 'addSlide', layout: 'Blank', where: 'end' }, text('Title', 60, 400, 'Alpha beta', align))
    const change = f.does(text('Note', x, 45, 'xxxx', 'left'))
    const found = fitsNoMore(f.deck, change, fonts)
    return found.map((m) => m.place + ' ' + m.error)
  })
}
it('D06 locates left aligned words when checking a new overlap', async () => {
  expect(await warningsFor('left')).toEqual([warned, [], []])
})
it('D06 locates centred words when checking a new overlap [cap:SL-17]', async () => {
  expect(await warningsFor('centre')).toEqual([[], warned, []])
})
it('D06 locates right aligned words when checking a new overlap [cap:SL-17]', async () => {
  expect(await warningsFor('right')).toEqual([[], [], warned])
})
