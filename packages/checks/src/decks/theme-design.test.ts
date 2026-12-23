import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { at, checkPackage, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, TryDeck } from './try-deck.ts'

function fill(deck: DeckReader, slide: string) {
  const result = read(deck, {
    what: 'object',
    place: 'Background of ' + slide,
    role: 'viewer',
    limit: 1,
    after: undefined,
  })
  if (isRefusal(result)) throw Error(result.message)
  return result.objects?.[0]?.text
}

it('D03 edits an imported theme while preserving shared color references, explicit overrides and supplemental fonts [cap:SL-05] [cap:CMD-DECK-SET-THEME]', () => {
  const source = new TryDeck()
  source.does(
    { edit: 'addSlide', layout: 'Title Only', title: 'Annual results', where: 'end' },
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    { edit: 'setBackground', slides: ['Slide 1'], background: { theme: 'accent1' } },
    { edit: 'setBackground', slides: ['Slide 2'], background: '#778899' },
    {
      edit: 'setTextStyle',
      at: 'Slide 1/Title 1',
      part: { find: 'Annual' },
      style: { font: 'Verdana', colour: '#505050' },
    },
  )
  const original = changedFile(asFile(source.deck), (path, text) =>
    path.startsWith('ppt/theme/')
      ? text
          .replace('1F4E79', '123456')
          .replace('typeface="Arial"', 'typeface="Aptos"')
          .replace('</a:majorFont>', '<a:font script="Jpan" typeface="Meiryo"/></a:majorFont>')
      : text,
  )
  const file = new TryDeck(saveSnapshot(readDeck(original).deck))
  expect(fill(file.deck, 'Slide 1')).toContain('#123456')
  const first = file.deck.slides[0]
  if (first === undefined) throw Error('Missing title slide')
  const before = asFile(file.deck)
  const received = file.tries({
    edit: 'setTheme',
    scope: { slide: first.id },
    colors: { accent1: '#135724' },
    fonts: { heading: 'Georgia' },
  })
  expect(received).not.toHaveProperty('refused')
  if (isRefusal(received)) throw Error(received.message)
  const bytes = asFile(file.deck)
  const opened = OfficePackage.open(bytes)
  expect(checkPackage(opened)).toEqual([])
  const deck = readDeck(bytes).deck
  expect(fill(deck, 'Slide 1')).toContain('#135724')
  expect(fill(deck, 'Slide 2')).toContain('#778899')
  const theme = opened.paths.find((path) => path.startsWith('ppt/theme/') && path.endsWith('.xml'))
  if (theme === undefined) throw Error('Missing design')
  const root = at(opened.xml(theme), 'a:themeElements')
  expect(at(root, 'a:clrScheme', 'a:accent1', 'a:srgbClr')?.attributes['val']).toBe('135724')
  expect(at(root, 'a:fontScheme', 'a:majorFont', 'a:latin')?.attributes['typeface']).toBe('Georgia')
  expect(at(root, 'a:fontScheme', 'a:minorFont', 'a:latin')?.attributes['typeface']).toBe('Arial')
  expect(at(root, 'a:fontScheme', 'a:majorFont', 'a:font')?.attributes['typeface']).toBe('Meiryo')
  const prior = OfficePackage.open(before)
  for (const path of opened.paths.filter((path) => /^ppt\/slides\/[^/]+\.xml$/.test(path)))
    expect(opened.xml(path)).toEqual(prior.xml(path))
  expect(JSON.stringify(opened.xml(first.path))).toContain('Verdana')
  file.shared.takeBack(received)
  expect(fill(file.deck, 'Slide 1')).toContain('#123456')
  expect(OfficePackage.open(asFile(file.deck)).xml(theme)).toEqual(prior.xml(theme))
})
