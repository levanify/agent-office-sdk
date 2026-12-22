import { isRefusal, LocalSession, type Refusal } from '@office/core'
import { child, childrenOf, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { sheet, workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function done<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}
function host() {
  let n = 0
  return {
    context: () => ({
      now: '2026-12-20T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'analysis' + ++n },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
const chart = 'Sheet1!Chart 1'
const input = { edit: 'setSeries', series: 'Costs', chart, fit: 'linear' } as const
const errors = { plusRange: 'Bounds!B2:B4', minusRange: 'Bounds!C2:C4' }
function data(kind: 'line' | 'scatter') {
  const book = new LocalSession(sheet, sheet.empty('Intervals'), host())
  done(
    book.edit([
      { edit: 'addSheet', name: 'Bounds' },
      {
        edit: 'setCells',
        at: 'Bounds!A2',
        values: [
          [3, '=A2*2', 1],
          [2, 0, 2],
          [7, 11, 5],
        ],
      },
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Day', 'Sales', 'Costs'],
          [1, 11, 5],
          [2, 15, 7],
          [3, 20, 8],
        ],
      },
      {
        edit: 'addChart',
        on: 'Sheet1!E2',
        kind,
        data:
          kind === 'line'
            ? { range: 'Sheet1!A1:C4' }
            : { points: [{ name: 'Costs', x: 'Sheet1!A2:A4', y: 'Sheet1!C2:C4' }] },
      },
    ]),
  )
  return book
}
function inspect(bytes: Uint8Array) {
  const pkg = OfficePackage.open(bytes)
  const tree = pkg.xml(pkg.paths.find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)) ?? '')
  if (tree === undefined) throw new Error('Missing chart part')
  const all = [...everyElement(tree)]
  const bars = all.find((e) => e.name === 'c:errBars')
  const side = (name: string) => {
    const source = child(child(bars, name), 'c:numRef')
    const points = childrenOf(child(source, 'c:numCache'), 'c:pt')
    return {
      from: textOf(child(source, 'c:f')),
      amounts: points.map((p) => [Number(p.attributes['idx']), Number(textOf(child(p, 'c:v')))]),
    }
  }
  return {
    plus: side('c:plus'),
    minus: side('c:minus'),
    axes: all.filter((e) => e.name === 'c:valAx').length,
    fit: all.some((e) => e.name === 'c:trendline'),
  }
}
function view(book: ReturnType<typeof data>) {
  const session = workbooks.open(done(book.save()), host())
  try {
    const bytes = done(session.exportOffice()).bytes
    return { bytes, ...inspect(bytes), title: done(session.outline(chart)).outline[0]?.title }
  } finally {
    session.dispose()
  }
}
it('H14 binds both error ranges to a fitted secondary line through undo, source edits, rename and XLSX reopen [cap:SH-60] [cap:CMD-SPREADSHEET-SET-SERIES]', () => {
  const book = data('line')
  try {
    const edit = { ...input, axis: 'second', errors }
    const before = view(book)
    for (const plusRange of ['Bounds!B2:B3', 'Bounds!A2:B3', 'Bounds!F2:F4', 'Gone!B2:B4']) {
      expect(book.edit([{ ...edit, errors: { ...errors, plusRange } }])).toMatchObject({ refused: 'invalid' })
    }
    expect(view(book).title).toBe(before.title)
    expect(book.edit([edit])).toMatchObject({ kind: 'edit' })
    const bound = view(book)
    expect(bound.axes).toBe(2)
    expect(bound.fit).toBe(true)
    expect(bound.plus).toEqual({
      from: 'Bounds!$B$2:$B$4',
      amounts: [
        [0, 6],
        [1, 0],
        [2, 11],
      ],
    })
    expect(bound.minus).toEqual({
      from: 'Bounds!$C$2:$C$4',
      amounts: [
        [0, 1],
        [1, 2],
        [2, 5],
      ],
    })
    expect(bound.title).toContain(bound.plus.from)
    expect(bound.title).toContain(bound.minus.from)
    done(book.undo())
    expect(view(book).title).toBe(before.title)
    done(book.redo())
    expect(view(book).plus).toEqual(bound.plus)
    done(
      book.edit([
        { edit: 'setCells', at: 'Bounds!A2', values: [[8]] },
        { edit: 'renameSheet', sheet: 'Bounds', name: 'Limits' },
      ]),
    )
    const changed = view(book)
    expect(changed.plus).toEqual({
      from: 'Limits!$B$2:$B$4',
      amounts: [
        [0, 16],
        [1, 0],
        [2, 11],
      ],
    })
    const reopened = done(workbooks.importOffice(changed.bytes, 'Intervals.xlsx', host()))
    try {
      done(reopened.edit([{ edit: 'setCells', at: 'Limits!C3', values: [[17]] }]))
      const after = inspect(done(reopened.exportOffice()).bytes)
      expect(after.minus).toEqual({
        from: 'Limits!$C$2:$C$4',
        amounts: [
          [0, 1],
          [1, 17],
          [2, 5],
        ],
      })
      expect(after.plus).toEqual(changed.plus)
      done(reopened.edit([{ ...input, errors: null }]))
      expect(inspect(done(reopened.exportOffice()).bytes).plus.amounts).toEqual([])
      done(reopened.undo())
      expect(inspect(done(reopened.exportOffice()).bytes)).toEqual(after)
    } finally {
      reopened.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('H14 rejects negative source cells and drops obsolete scatter error amounts until repaired [cap:SH-60] [cap:CMD-SPREADSHEET-SET-SERIES]', () => {
  const book = data('scatter')
  try {
    const cell = (amount: number) => done(book.edit([{ edit: 'setCells', at: 'Bounds!C3', values: [[amount]] }]))
    cell(-1)
    expect(book.edit([{ ...input, errors }])).toMatchObject({ refused: 'invalid' })
    cell(12)
    expect(book.edit([{ ...input, errors }])).toMatchObject({ kind: 'edit' })
    expect(view(book).minus.amounts).toEqual([
      [0, 1],
      [1, 12],
      [2, 5],
    ])
    cell(-1)
    expect(view(book).minus.amounts).toEqual([
      [0, 1],
      [2, 5],
    ])
    cell(14)
    expect(view(book).minus.amounts).toEqual([
      [0, 1],
      [1, 14],
      [2, 5],
    ])
  } finally {
    book.dispose()
  }
})
