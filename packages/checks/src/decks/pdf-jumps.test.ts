import { readFile } from 'node:fs/promises'
import { isRefusal, type SlideOutput } from '@office/core'
import { pages, type DeckReader } from '@office/deck'
import { loadFonts } from '@office/draw'
import { pagesToPdf } from '@office/server'
import { expect, it } from 'vitest'
import { filled, reopened } from './try-deck.ts'

const fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
async function clicks(deck: DeckReader, place: string | undefined, slides?: SlideOutput) {
  const planned = pages(deck, place, fonts, slides)
  if (isRefusal(planned)) throw new Error(planned.message)
  const { bytes } = await pagesToPdf(planned, fonts, { title: 'Jumps', made: new Date(0) })
  const objects = new Map(
    [
      ...Buffer.from(bytes)
        .toString('latin1')
        .matchAll(/(\d+) 0 obj\n([^]*?)\nendobj/g),
    ].map((m) => [m[1], m[2] ?? '']),
  )
  const all = [...objects.values()],
    order = [...(all.find((o) => /\/Type \/Pages\b/.test(o)) ?? '').matchAll(/(\d+) 0 R/g)].map((m) => m[1])
  const named = new Map(
    all.flatMap((o) => [...o.matchAll(/\(([^)]*)\) \[(\d+) 0 R \/XYZ/g)].map((m) => [m[1], order.indexOf(m[2]) + 1])),
  )
  return order.map((number) =>
    [...(/\/Annots \[([^\]]*)\]/.exec(objects.get(number) ?? '')?.[1] ?? '').matchAll(/(\d+) 0 R/g)].map((m) => {
      const link = objects.get(m[1]) ?? '',
        action = objects.get(/\/A (\d+) 0 R/.exec(link)?.[1] ?? '') ?? link
      return named.get(/\/D \(([^)]*)\)/.exec(action)?.[1]) ?? /\/URI \(([^)]*)\)/.exec(action)?.[1]
    }),
  )
}
function agenda(): DeckReader {
  const file = filled()
  file.does(
    { edit: 'setHyperlink', at: 'Slide 1/Content Placeholder 2', part: { find: 'First point' }, to: 'Slide 3' },
    { edit: 'setHyperlink', at: 'Slide 1/Content Placeholder 2', part: { find: 'Second' }, to: 'https://example.com/' },
    { edit: 'setNavigation', at: 'Slide 3/Oval 2', trigger: 'click', action: { slide: 'Slide 1' } },
    { edit: 'setNavigation', at: 'Slide 2/Picture 3', trigger: 'click', action: { slide: 'Slide 3' } },
  )
  return reopened(file.deck)
}

it('T14 jumps from words and grouped objects to the page of another slide in a PDF [cap:SL-63]', async () => {
  expect(await clicks(agenda(), undefined)).toEqual([[3, 'https://example.com/'], [3], [1]])
})
it('T14 follows a jump to where its slide is printed and drops it when the slide is left out [cap:SL-63]', async () => {
  const deck = agenda()
  expect(await clicks(deck, undefined, { numbers: [3, 1] })).toEqual([[2], [1, 'https://example.com/']])
  expect(await clicks(deck, undefined, { numbers: [1, 2] })).toEqual([['https://example.com/'], []])
  expect(await clicks(deck, 'Slide 3')).toEqual([[]])
  expect(await clicks(deck, undefined, { layout: 'notes', numbers: [2, 3] })).toEqual([[2], []])
  expect(await clicks(deck, undefined, { layout: 'handouts4' })).toEqual([['https://example.com/']])
})
