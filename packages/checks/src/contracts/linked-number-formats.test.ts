import { Schema } from 'effect'
import { Address, ArtifactId, isRefusal, type Context, type LinkedRange } from '@office/core'
import { deck as deckType, emptyDeck, valueAt as onSlide } from '@office/deck'
import { doc as docType, emptyDocument, valueAt as inText } from '@office/doc'
import { shelfContext, type Link } from '@office/draw'
import { emptyWorkbook, sheet as sheetType, valueAt } from '@office/sheet'
import { describe, expect, it } from 'vitest'

const artifact = 'a_model'
function source() {
  const book = emptyWorkbook('Model'),
    run = (name: string, input: object): void => {
      const ready = sheetType.listed(name)?.prepare(book, input, shelfContext())
      if (ready === undefined || isRefusal(ready)) throw new Error(ready?.message ?? name)
      ready.run(book)
    }
  const put = (value: number, numberFormat: string): void => {
    run('setCells', { at: 'Sheet1!A1', values: [[value]] })
    run('setStyle', { range: 'Sheet1!A1', numberFormat })
  }
  const linked = (id: string, address: string): LinkedRange | undefined => {
    const value = id === artifact ? valueAt(book, address) : undefined
    return value === undefined
      ? undefined
      : {
          ...value,
          artifact: Schema.decodeUnknownSync(ArtifactId)(id),
          address: Schema.decodeUnknownSync(Address)(value.at),
          revision: 1,
        }
  }
  return { put, linked }
}
interface Opened {
  readonly run: (name: string, input: object) => void
  readonly shown: () => string
  readonly links: () => readonly Link[]
}
function inDeck(context: Context): Opened {
  const deck = emptyDeck('Linked'),
    run = (name: string, input: object): void => {
      const ready = deckType.listed(name)?.prepare(deck, input, context)
      if (ready === undefined || isRefusal(ready)) throw new Error(ready?.message ?? name)
      ready.run(deck)
    }
  run('addSlide', { layout: 'Title Only', where: 'end', title: 'Net  USD' })
  return { run, shown: () => onSlide(deck, 'Slide 1/Title 1')?.shown[0]?.[0] ?? '', links: () => deck.margin.links }
}
function inDocument(context: Context): Opened {
  const text = emptyDocument('Linked'),
    run = (name: string, input: object): void => {
      const ready = docType.listed(name)?.prepare(text, input, context)
      if (ready === undefined || isRefusal(ready)) throw new Error(ready?.message ?? name)
      ready.run(text)
    }
  run('insertBlocks', { where: 'start', blocks: [{ paragraph: 'Net  USD' }] })
  return { run, shown: () => inText(text, 'paragraph 1')?.shown[0]?.[0] ?? '', links: () => text.margin.links }
}
function inBook(context: Context): Opened {
  const book = emptyWorkbook('Linked'),
    run = (name: string, input: object): void => {
      const ready = sheetType.listed(name)?.prepare(book, input, context)
      if (ready === undefined || isRefusal(ready)) throw new Error(ready?.message ?? name)
      ready.run(book)
    }
  return {
    run,
    shown: () => `Net ${valueAt(book, 'Sheet1!B2')?.shown[0]?.[0] ?? ''} USD`,
    links: () => book.margin.links,
  }
}
const files = [
  { name: 'a deck', open: inDeck, place: { at: 'Slide 1/Title 1', part: { from: 4, to: 4 } } },
  { name: 'a document', open: inDocument, place: { at: 'paragraph 1', part: { from: 4, to: 4 } } },
  { name: 'a workbook', open: inBook, place: { at: 'Sheet1!B2' } },
] as const

describe.each(files)('the look of a linked number in $name', ({ open, place }) => {
  it('L04 follows the format of the source when nobody asked for another one', () => {
    const from = source()
    from.put(48.21, '#,##0.0')
    const file = open(shelfContext(from.linked))
    file.run('linkTo', { ...place, artifact, address: 'Sheet1!A1' })
    expect(file.shown()).toBe('Net 48.2 USD')
    for (const [value, format, shown] of [
      [0.125, '0.0%', '12.5%'],
      [1234, '#,##0', '1,234'],
      [7, '"US$"0.00', 'US$7.00'],
    ] as const) {
      from.put(value, format)
      file.run('updateLinks', { links: 'all' })
      expect([file.shown(), file.links().map((l) => l.shown)]).toEqual([`Net ${shown} USD`, [shown]])
    }
  })
  it('L04 keeps a format that somebody asked for, whatever the source does', () => {
    const from = source()
    from.put(48.21, '#,##0.0')
    const file = open(shelfContext(from.linked))
    file.run('linkTo', { ...place, artifact, address: 'Sheet1!A1', format: '0.00' })
    expect(file.shown()).toBe('Net 48.21 USD')
    from.put(0.125, '0.0%')
    for (let turn = 0; turn < 2; turn++) {
      file.run('updateLinks', { links: 'all' })
      expect(file.shown()).toBe('Net 0.13 USD')
    }
  })
})
