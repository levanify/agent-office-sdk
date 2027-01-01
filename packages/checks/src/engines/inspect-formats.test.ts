import { Schema } from 'effect'
import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function details(text: string | undefined): unknown {
  if (text === undefined) throw Error('Missing format')
  return Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(JSON.parse(text))
}

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}

it('S14 inspects a named rule, changes priority and stops relative and numeric conditions on the first match [cap:SH-16] [cap:SH-18] [cap:CMD-SPREADSHEET-SET-CONDITIONAL-FORMATS]', () => {
  const context = shelfContext(),
    host = { context: () => context },
    book = workbooks.create('Priority', host)
  try {
    const rules = 'Sheet1!@formats',
      cell = rules + ':B2'
    const numeric = { when: 'value', is: 'lessThan', value: 10, look: { fill: '#112233' }, stop: true } as const
    const relative = { when: 'formula', formula: '=B2>$A2', look: { fill: '#AABBCC', bold: true } } as const
    accepted(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A2',
          values: [
            [1, 4],
            [2, 3],
          ],
        },
        { edit: 'setConditionalFormats', range: 'Sheet1!B2:B3', rules: [numeric, relative] },
      ]),
    )
    const first = book.objects(rules, { limit: 1 })
    expect(isRefusal(first)).toBe(false)
    const head = accepted(first)
    expect(head.next).toBeDefined()
    const entry = head.objects[0]
    expect(entry?.kind).toBe('conditionalFormat')
    expect(details(entry?.text)).toMatchObject({ priority: 1, stop: true, areas: ['Sheet1!B2:B3'], kind: 'cellIs' })
    const tail = accepted(book.objects(rules, { after: head.next ?? '', limit: 1 })).objects[0]
    expect(details(tail?.text)).toMatchObject({ priority: 2, formulas: ['B2>$A2'] })
    const effect = () => details(accepted(book.objects(cell)).objects[0]?.text)
    expect(effect()).toMatchObject({ matched: [entry?.id], fill: '#112233', bold: false })
    const move = { edit: 'setConditionalFormats', only: { sheet: 'Sheet1', rule: 2 }, place: 1 } as const
    accepted(book.edit([move]))
    expect(effect()).toMatchObject({ matched: [tail?.id, entry?.id], fill: '#AABBCC', bold: true })
    accepted(
      book.edit([
        { edit: 'setConditionalFormats', only: { sheet: 'Sheet1', rule: 1 }, rules: [{ ...relative, stop: true }] },
      ]),
    )
    expect(effect()).toMatchObject({ matched: [tail?.id], fill: '#AABBCC' })
    accepted(book.undo())
    expect(effect()).toMatchObject({ matched: [tail?.id, entry?.id] })
    accepted(book.redo())
    expect(effect()).toMatchObject({ matched: [tail?.id] })
    accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A2', values: [[8]] }]))
    expect(effect()).toMatchObject({ matched: [entry?.id], fill: '#112233' })
    for (const suffix of [':B2:B4', ':B0', ':', ':1', ':B2!D2'])
      expect(isRefusal(book.objects(rules + suffix))).toBe(true)
  } finally {
    book.dispose()
  }
})

it('S14 inspects matching bar endpoints, icons, negative inputs, equal gradients and blank domains [cap:SH-17] [cap:CMD-SPREADSHEET-SET-CONDITIONAL-FORMATS]', () => {
  const context = shelfContext(),
    host = { context: () => context },
    book = workbooks.create('Indicators', host)
  try {
    accepted(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            [-8, -8, -8],
            [0, 0, 0],
            [24, 24, 24],
            [24, 24, 24],
          ],
        },
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!A1:A5',
          rules: [{ when: 'bar', colour: '#0033FF', valueShown: false }],
        },
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!B1:B5',
          rules: [{ when: 'icons', icons: '3Flags', from: ['min', { at: 'num', value: 0 }, { at: 'num', value: 24 }] }],
        },
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!C1:C5',
          rules: [
            {
              when: 'colourScale',
              stops: [
                { at: 'min', colour: '#113355' },
                { at: { at: 'num', value: 0 }, colour: '#66BBEE' },
                { at: 'max', colour: '#DDEE11' },
              ],
            },
          ],
        },
        { edit: 'setConditionalFormats', range: 'Sheet1!D1:D5', rules: [{ when: 'bar', colour: '#FF0077' }] },
      ]),
    )
    const inspect = (address: string) => book.objects('Sheet1!@formats:' + address)
    expect(isRefusal(inspect('A1'))).toBe(false)
    const effect = (address: string) => details(accepted(inspect(address)).objects[0]?.text)
    expect(effect('A1')).toMatchObject({ valueHidden: true, bar: { axis: 0.25, from: 0, to: 0.25 } })
    expect(effect('A2')).toMatchObject({ bar: { axis: 0.25, from: 0.25, to: 0.25 } })
    expect(effect('A3')).toMatchObject({ bar: { axis: 0.25, from: 0.25, to: 1 } })
    expect(effect('B1')).toHaveProperty('icon')
    expect(effect('B1')).not.toEqual(effect('B2'))
    expect(effect('B3')).toEqual(effect('B4'))
    expect(effect('C1')).toMatchObject({ fill: '#113355' })
    expect(effect('C2')).toMatchObject({ fill: '#66BBEE' })
    expect(effect('C3')).toMatchObject({ fill: '#DDEE11' })
    expect(effect('C4')).toMatchObject({ fill: '#DDEE11' })
    for (const spot of ['A5', 'B5', 'C5', 'D1', 'D5'])
      expect(effect(spot)).toMatchObject({ matched: [], valueHidden: false })
  } finally {
    book.dispose()
  }
})
