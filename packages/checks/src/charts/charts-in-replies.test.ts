import { Schema } from 'effect'
import {
  Address,
  ArtifactId,
  OpenArtifact,
  type ArtifactType,
  type Context,
  type Recorded,
  type WhatChanged,
} from '@office/core'
import { changed as changedInDeck, deck as deckType, emptyDeck } from '@office/deck'
import { changed as changedInDoc, chartsRead as chartsInText, doc as docType, emptyDocument } from '@office/doc'
import { openChart, shelfContext, type HasCharts } from '@office/draw'
import { changedPlaces, chartsRead, emptyWorkbook, sheet as sheetType, valueAt } from '@office/sheet'
import { describe, expect, it } from 'vitest'

interface Edit {
  readonly edit: string
  readonly [field: string]: unknown
}
interface File {
  readonly run: (...edits: readonly Edit[]) => string
  readonly undo: () => void
  readonly least: (chart: string) => number | undefined
}
function opened<Reader, Writer extends Reader>(
  type: ArtifactType<string, Reader, Writer>,
  bytes: Uint8Array,
  context: Context,
  replies: (reader: Reader, recorded: Recorded) => WhatChanged,
  charts: (reader: Reader) => HasCharts,
): File {
  const file = new OpenArtifact(type, bytes),
    settle = { now: '2026-12-19T09:00:00', fresh: 'no' } as const
  let last: Recorded | undefined
  const made = (done: ReturnType<typeof file.request>): Recorded => {
    if ('refusal' in done) throw new Error(done.refusal.message)
    return done
  }
  return {
    run: (...edits) => {
      last = made(file.request([...edits], context, settle))
      return replies(file.reader, last).notes.join('. ')
    },
    undo: () => {
      if (last !== undefined) made(file.accept(last.undo, settle, {}, 'undo'))
    },
    least: (name) => {
      const { charts: all } = charts(file.reader),
        at = all.find(name),
        files = typeof at === 'string' ? all.files(at) : undefined,
        chart = files === undefined ? undefined : openChart(files)
      if (chart?.kind !== 'editable' || chart.chart.spec.plot.kind !== 'axes')
        throw new Error(`There is no chart ${name}`)
      return chart.chart.spec.plot.first.y.least
    },
  }
}
const asked = { read: new Set<string>(), most: 20 },
  artifact = 'a_model'
function model() {
  const book = emptyWorkbook('Model'),
    set = (at: string, values: readonly (readonly (string | number)[])[]): void => {
      const ready = sheetType.listed('setCells')?.prepare(book, { at, values }, shelfContext())
      if (ready === undefined || 'refused' in ready) throw new Error('The cells were refused')
      ready.run(book)
    }
  set('Sheet1!A1', [
    ['Year', 'Cloud'],
    ['2024', 90],
    ['2025', 95],
    ['2026', 100],
  ])
  const linked: Context['linked'] = (id, address) => {
    const value = id === artifact ? valueAt(book, address) : undefined
    return value === undefined
      ? undefined
      : {
          ...value,
          artifact: Schema.decodeUnknownSync(ArtifactId)(id),
          address: Schema.decodeUnknownSync(Address)(address),
          revision: 1,
          mark: JSON.stringify(value.rows),
          old: false,
          at: address,
          format: undefined,
        }
  }
  return { set, linked }
}
const inDeck = (linked?: Context['linked']): File =>
  opened(
    deckType,
    deckType.save(emptyDeck('Replies')),
    shelfContext(linked),
    (reader, recorded) => changedInDeck(reader, recorded, asked),
    (reader) => reader,
  )
const inDocument = (): File =>
  opened(
    docType,
    docType.save(emptyDocument('Replies')),
    shelfContext(),
    (reader, recorded) => changedInDoc(reader, recorded, asked),
    chartsInText,
  )
const inBook = (): File =>
  opened(
    sheetType,
    sheetType.save(emptyWorkbook('Replies')),
    shelfContext(),
    (reader, recorded) => changedPlaces(reader, recorded, asked),
    chartsRead,
  )
const of = (values: readonly number[]): object => ({
    labels: values.map((_, i) => `L${i + 1}`),
    series: [{ name: 'One', values }],
  }),
  opens = 'starts automatically now, and no longer at 0, because a number below 0 came in',
  outside = 'Some numbers lie outside the value axis, which was set to start at 80'

describe('what a reply says about the axis of a chart', () => {
  it('H06 lets a written 0 go for a number below zero on a slide and in a document, says so, and undo brings it back', () => {
    const deck = inDeck(),
      text = inDocument()
    deck.run({ edit: 'addSlide', layout: 'Title Only', where: 'end' })
    deck.run({ edit: 'addChart', on: 'Slide 1', kind: 'column', data: of([90, 95, 100]) })
    text.run({ edit: 'addChart', where: 'end', kind: 'column', data: of([90, 95, 100]) })
    for (const [file, chart] of [
      [deck, 'Slide 1/Chart 2'],
      [text, 'Chart 1'],
    ] as const) {
      expect(file.least(chart)).toBe(0)
      expect(file.run({ edit: 'setChartData', chart, data: of([90, -5, 100]) })).toContain(opens)
      expect(file.least(chart)).toBeUndefined()
      file.undo()
      expect(file.least(chart)).toBe(0)
      expect(file.run({ edit: 'setChartData', chart, data: of([91, 95, 100]) })).not.toContain('axis')
    }
  })
  it('H06 H12 does the same on a sheet when a cell changes, and when a hidden row with such a number is shown', () => {
    const file = inBook(),
      chart = 'Sheet1!Chart 1'
    file.run({
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['Year', 'Cloud'],
        ['2024', 90],
        ['2025', 95],
        ['2026', 100],
      ],
    })
    file.run({ edit: 'addChart', on: 'Sheet1!F2', kind: 'column', data: { range: 'Sheet1!A1:B4' } })
    file.run({ edit: 'setHidden', rows: 'Sheet1!4:4', hidden: true })
    expect(file.run({ edit: 'setCells', at: 'Sheet1!B4', values: [[-100]] })).not.toContain('axis')
    expect(file.least(chart)).toBe(0)
    expect(file.run({ edit: 'setHidden', rows: 'Sheet1!4:4', hidden: false })).toContain(opens)
    expect(file.least(chart)).toBeUndefined()
    file.undo()
    expect(file.least(chart)).toBe(0)
    expect(file.run({ edit: 'setCells', at: 'Sheet1!B3', values: [[-5]] })).toContain(
      `Chart 1: The value axis ${opens}`,
    )
    expect(file.least(chart)).toBeUndefined()
    file.undo()
    expect(file.least(chart)).toBe(0)
    expect(file.run({ edit: 'setCells', at: 'Sheet1!D9', values: [[-5]] })).not.toContain('axis')
    file.run({ edit: 'setAxis', chart, axis: 'values', least: 0 })
    expect(file.run({ edit: 'setHidden', rows: 'Sheet1!4:4', hidden: false })).toContain(
      'Some numbers lie outside the value axis, which was set to start at 0',
    )
  })
  it('H06 L04 does the same when the source of a linked chart has moved', () => {
    const { set, linked } = model(),
      deck = inDeck(linked),
      chart = 'Slide 1/Chart 2'
    deck.run({ edit: 'addSlide', layout: 'Title Only', where: 'end' })
    deck.run({ edit: 'addChart', on: 'Slide 1', kind: 'column', data: { artifact, range: 'Sheet1!A1:B4' } })
    expect(deck.least(chart)).toBe(0)
    set('Sheet1!B3', [[-5]])
    expect(deck.run({ edit: 'updateLinks', links: 'all' })).toContain(opens)
    expect(deck.least(chart)).toBeUndefined()
    deck.undo()
    expect(deck.least(chart)).toBe(0)
  })
  it('H06 keeps a minimum other than 0, and says that numbers lie outside of it', () => {
    const deck = inDeck(),
      file = inBook(),
      chart = 'Slide 1/Chart 2'
    deck.run({ edit: 'addSlide', layout: 'Title Only', where: 'end' })
    deck.run({ edit: 'addChart', on: 'Slide 1', kind: 'column', data: of([90, 95, 100]) })
    expect(deck.run({ edit: 'setAxis', chart, axis: 'values', least: 80 })).not.toContain('outside')
    expect(deck.run({ edit: 'setChartData', chart, data: of([90, -5, 100]) })).toContain(outside)
    expect(deck.least(chart)).toBe(80)
    file.run({
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['Year', 'Cloud'],
        ['2024', 90],
        ['2025', 95],
      ],
    })
    file.run({ edit: 'addChart', on: 'Sheet1!F2', kind: 'column', data: { range: 'Sheet1!A1:B3' } })
    file.run({ edit: 'setAxis', chart: 'Sheet1!Chart 1', axis: 'values', least: 80 })
    expect(file.run({ edit: 'setCells', at: 'Sheet1!B3', values: [[70]] })).toContain(outside)
    expect(file.least('Sheet1!Chart 1')).toBe(80)
  })
})
