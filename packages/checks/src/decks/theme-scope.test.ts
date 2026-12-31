import { taking, isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { asFile, changedFile, TryDeck } from './try-deck.ts'

function inspect(deck: DeckReader, slide: string) {
  const result = read(deck, { what: 'object', place: 'Theme of ' + slide, role: 'editor', limit: 1, after: undefined })
  if (isRefusal(result)) throw Error(result.message)
  const item = result.objects?.[0]
  expect(item?.kind).toBe('theme')
  if (item === undefined) throw Error('Missing theme')
  return Schema.decodeUnknownSync(
    taking({
      colors: Schema.Record(Schema.String, Schema.String),
      fonts: Schema.Record(Schema.String, Schema.String),
      slides: Schema.Array(Schema.String),
    }),
  )(JSON.parse(item.text))
}

it('D03 separates shared slide designs from individual overrides and the notes theme [cap:SL-05] [cap:CMD-DECK-SET-THEME]', () => {
  const original = new TryDeck()
  original.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  const imported = readDeck(
    changedFile(asFile(original.deck), (path, text) =>
      path.startsWith('ppt/slideLayouts/')
        ? text.replace('name="Blank"', 'name="Booklet"')
        : path.startsWith('ppt/theme/')
          ? text.replace('1F4E79', '332211')
          : text,
    ),
  ).deck
  const file = new TryDeck(undefined, { others: new Map([['a_other', imported]]), shared: new Set(['a_other']) })
  file.does(
    { edit: 'addSlide', layout: 'Title Only', title: 'Plan', where: 'end', notes: 'Private' },
    { edit: 'duplicateSlide', slide: 'Slide 1', from: { artifact: 'a_other', revision: 1 } },
  )
  const ready = new TryDeck(saveSnapshot(readDeck(asFile(file.deck)).deck))
  const first = inspect(ready.deck, 'Slide 1')
  const second = inspect(ready.deck, 'Slide 2')
  expect(first).toMatchObject({ colors: { accent1: '#1F4E79' }, slides: ['Slide 1'] })
  expect(second).toMatchObject({ colors: { accent1: '#332211' }, slides: ['Slide 2'] })
  const notesTheme = ready.deck.paths.find((path) => path.startsWith('ppt/notesMasters/') && path.endsWith('.xml'))
  const notes = ready.deck.related(notesTheme ?? '', 'theme')
  if (notes === undefined) throw Error('Missing notes design')
  const before = ready.deck.tree(notes)
  const edit = {
    edit: 'setTheme',
    scope: { slide: 'Slide 2' },
    colors: { dark1: '#112233', light2: '#fefefe', hyperlink: '#223344', followedHyperlink: '#667788' },
    fonts: { headingEastAsian: 'Yu Gothic', bodyComplex: 'Arabic Typesetting' },
  }
  ready.does(edit)
  const next = inspect(ready.deck, 'Slide 2')
  expect(next).toMatchObject({ colors: { ...edit.colors, light2: '#FEFEFE' }, fonts: edit.fonts })
  expect(inspect(ready.deck, 'Slide 1')).toEqual(first)
  const applied = ready.does({ edit: 'setTheme', scope: 'all', colors: next.colors, fonts: next.fonts })
  const bytes = asFile(ready.deck)
  expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
  const reopened = readDeck(bytes).deck
  expect(inspect(reopened, 'Slide 1')).toEqual({ ...next, slides: ['Slide 1'] })
  expect(inspect(reopened, 'Slide 2')).toEqual(next)
  expect(ready.deck.tree(notes)).toEqual(before)
  ready.shared.takeBack(applied)
  expect(inspect(ready.deck, 'Slide 1')).toEqual(first)
  expect(inspect(ready.deck, 'Slide 2')).toEqual(next)
  const prior = ready.save()
  for (const attempt of [
    { scope: { slide: 'Slide 1/Title 1' } },
    { scope: { slide: 'Slide 1/Notes' } },
    { colors: { unknown: '#FF0000' } },
    { fonts: { heading: '+mj-lt' } },
    { fonts: { heading: 'A\nB' } },
    { fonts: { body: 'f'.repeat(101) } },
  ]) {
    expect(ready.tries({ ...edit, ...attempt })).toHaveProperty('refused', 'invalid')
    expect(ready.save()).toEqual(prior)
  }
})
