import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { openSnapshot, readSheet, workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { Schema } from 'effect'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}

it('S14 S18 reads only the chosen sheet and respects protected formats during table growth [cap:SH-16] [cap:SH-18] [cap:CMD-SPREADSHEET-SET-CONDITIONAL-FORMATS]', () => {
  const context = shelfContext(),
    host = { context: () => context }
  const book = workbooks.create('Rules', host)
  try {
    const sheet = "North's deals",
      on = "'North''s deals'!",
      all = on + '@formats'
    const activate = {
      edit: 'setConditionalFormats',
      range: on + 'B2:B3',
      rules: [{ when: 'value', is: 'greaterThan', value: 1, look: { fill: '#123456' } }],
    } satisfies WorkbookEdit
    accepted(
      book.edit([
        { edit: 'addSheet', name: sheet },
        {
          edit: 'setCells',
          at: on + 'A1',
          values: [
            ['City', 'Order'],
            ['Lille', 2],
            ['Paris', 4],
          ],
        },
        { edit: 'setTable', name: 'Orders', range: on + 'A1:B3' },
        activate,
      ]),
    )
    const details = () => {
      const item = accepted(book.objects(all)).objects[0]
      return Schema.decodeUnknownSync(Schema.Struct({ priority: Schema.Finite, areas: Schema.Array(Schema.String) }))(
        JSON.parse(item?.text ?? '{}'),
      )
    }
    expect(details()).toEqual({ priority: 1, areas: [on + 'B2:B3'] })
    expect(accepted(book.objects('Sheet1!@formats')).objects).toEqual([])
    expect(isRefusal(book.objects(all, { after: '99' }))).toBe(true)
    expect(isRefusal(book.objects(all, { limit: 501 }))).toBe(true)
    const find = { text: 'Lille', inside: 'value', matchCase: false, wholeCell: true } as const
    expect(isRefusal(book.objects(all, { find }))).toBe(true)
    accepted(book.edit([{ edit: 'protectSheet', sheet, on: true, editable: on + 'A4:B4' }]))
    const grow = { edit: 'setCells', at: on + 'A4', values: [['Nice', 8]] } satisfies WorkbookEdit
    expect(book.edit([grow, { ...activate, range: on + 'A4:B4' }])).toMatchObject({ refused: 'not_allowed' })
    expect(accepted(accepted(book.range(on + 'B4')).read()).cells[0]?.[0]?.state).toBe('empty')
    accepted(book.edit([grow]))
    expect(details().areas).toEqual([on + 'B2:B3'])
    const snapshot = openSnapshot(accepted(book.save()))
    for (const role of ['owner', 'editor', 'commenter', 'viewer'] as const) {
      const seen = accepted(
        readSheet(snapshot, { role, what: 'object', place: all + ':B2', limit: 1, after: undefined }),
      )
      expect(seen.objects?.[0]?.text).toContain('#123456')
      const outside = accepted(
        readSheet(snapshot, { role, what: 'object', place: all + ':B4', limit: 1, after: undefined }),
      )
      expect(outside.objects?.[0]?.text).not.toContain('#123456')
    }
  } finally {
    book.dispose()
  }
})

it('S14 uses the observed percentile, skips blanks and treats a flat scale consistently after edits [cap:SH-17] [cap:CMD-SPREADSHEET-SET-CONDITIONAL-FORMATS]', () => {
  const context = shelfContext(),
    host = { context: () => context },
    book = workbooks.create('Thresholds', host)
  try {
    const range = 'Sheet1!A1:A5'
    accepted(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[-8], [0], [0], [24]] },
        {
          edit: 'setConditionalFormats',
          range,
          rules: [
            {
              when: 'colourScale',
              stops: [
                { at: 'min', colour: '#FF1122' },
                { at: { at: 'percentile', value: 50 }, colour: '#BB2233' },
                { at: 'max', colour: '#3333AA' },
              ],
            },
          ],
        },
      ]),
    )
    const inspect = (n: number) => {
      const object = accepted(book.objects('Sheet1!@formats:A' + n)).objects[0]
      return Schema.decodeUnknownSync(
        Schema.Struct({ fill: Schema.NullOr(Schema.String), matched: Schema.Array(Schema.String) }),
      )(JSON.parse(object?.text ?? '{}'))
    }
    expect(inspect(2).fill).toBe('#BB2233')
    expect(inspect(2)).toEqual(inspect(3))
    expect(inspect(5).matched).toEqual([])
    accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[7], [7], [7], [7]] }]))
    expect(inspect(1)).toEqual(inspect(4))
    expect(inspect(1).fill).toBe('#3333AA')
    accepted(book.undo())
    expect(inspect(1).fill).toBe('#FF1122')
    accepted(book.redo())
    expect(inspect(3)).toEqual(inspect(4))
  } finally {
    book.dispose()
  }
})
