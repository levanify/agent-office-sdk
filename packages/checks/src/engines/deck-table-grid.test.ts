import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { at, attribute, checkPackage, childrenOf, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { TryDeck } from '../decks/try-deck.ts'
import { bothOrders } from '../decks/two-authors.ts'

const table = 'Slide 1/Totals'
const blank = { edit: 'addSlide', layout: 'Blank', where: 'end' } as const
const content = [
  ['West', 'East', 'Total'],
  ['12', '15', '27'],
  ['6', '4', '10'],
]
const add = {
  edit: 'addTable' as const,
  slide: 'Slide 1',
  name: 'Totals',
  content,
  position: { x: 50, y: 40, width: 360, height: 150 },
}
const insertRow = { edit: 'insertTableRows' as const, table, before: 2, content: [['Local', '3', '5']] }
const insertColumn = {
  edit: 'insertTableColumns' as const,
  table,
  before: 2,
  content: [['Central'], ['9'], ['6'], ['8']],
}
const merge = { edit: 'mergeTableCells' as const, table, cells: 'A1:B2', merge: true }
const split = { ...merge, cells: 'B2', merge: false }
const write = (cells: string, text: string) => ({ edit: 'setTableCells' as const, table, cells, content: [[text]] })
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Show = ReturnType<typeof decks.open>
function setup() {
  const host = new TryDeck()
  host.does(blank, add)
  return { host, show: decks.open(host.save(), { context: host.context }) }
}
function inspect(show: Show, suffix = '') {
  return done(show.read({ what: 'object', place: table + suffix })).objects?.[0]
}
const values = (show: Show) =>
  done(show.read({ what: 'content', place: table })).cells?.map((line) => line.map((cell) => cell.value))
const comment = (show: Show) => done(show.read({ what: 'comments', place: table })).comments?.[0]
function saved(show: Show) {
  const pack = OfficePackage.open(done(show.exportOffice()).bytes)
  expect(checkPackage(pack)).toEqual([])
  const slide = pack.xml(pack.paths.find((p) => /^ppt\/slides\/[^/]+\.xml$/.test(p)) ?? '')
  if (!slide) throw new Error('Missing slide')
  const grid = [...everyElement(slide)].find((n) => n.name === 'a:tbl')
  if (!grid) throw new Error('Missing table')
  const markers = (name: string) =>
    [...everyElement(grid)].filter((node) => node.name === name).map((node) => attribute(node, 'val'))
  const rows = markers('a16:rowId'),
    columns = markers('a16:colId')
  const cell = (row: number, column: number) => childrenOf(childrenOf(grid, 'a:tr')[row - 1], 'a:tc')[column - 1]
  return { pack, rows, columns, cell }
}
it('D09 inserts and deletes slide table axes while persistent IDs and a cell comment follow the content [cap:SL-29] [cap:CMD-DECK-ADD-TABLE] [cap:CMD-DECK-INSERT-TABLE-ROWS] [cap:CMD-DECK-INSERT-TABLE-COLUMNS] [cap:CMD-DECK-DELETE-TABLE-ROWS] [cap:CMD-DECK-DELETE-TABLE-COLUMNS]', () => {
  const { show, host } = setup()
  try {
    done(show.edit([{ edit: 'addComment', at: table + '/B2', text: 'Reconcile' }]))
    const before = saved(show)
    expect(new Set(before.rows).size).toBe(3)
    expect(new Set(before.columns).size).toBe(3)
    done(show.edit([insertRow, insertColumn]))
    const added = saved(show)
    expect(added.rows.filter((_, i) => i !== 1)).toEqual(before.rows)
    expect(added.columns.filter((_, i) => i !== 1)).toEqual(before.columns)
    expect(comment(show)).toMatchObject({ place: table + '/C3', text: 'Reconcile' })
    const expected = {
      rows: added.rows.map((id) => ({ id: 'w_x' + id, height: 50 })),
      columns: added.columns.map((id) => ({ id: 'g_x' + id, width: 120 })),
      spans: [],
    }
    expect(inspect(show)).toMatchObject({ tableGrid: expected })
    expect(done(show.read({ what: 'content', place: table })).text).toMatchObject([{ tableGrid: expected }])
    done(show.undo())
    expect(values(show)).toEqual(content)
    expect(comment(show)?.place).toBe(table + '/B2')
    done(show.redo())
    const again = done(decks.importOffice(added.pack.save(), 'Grid.pptx', { context: host.context }))
    try {
      expect(inspect(again)).toMatchObject({ tableGrid: expected })
      done(
        again.edit([
          { edit: 'deleteTableRows', table, rows: [2] },
          { edit: 'deleteTableColumns', table, columns: [2] },
        ]),
      )
      expect(values(again)).toEqual(content)
      const removed = saved(again)
      expect(removed.rows).toEqual(before.rows)
      expect(removed.columns).toEqual(before.columns)
      done(again.undo())
      expect(inspect(again)).toMatchObject({ tableGrid: expected })
      done(again.redo())
      expect(values(again)).toEqual(content)
    } finally {
      again.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D09 inspects two-dimensional native spans and refuses a partial overlap or covered write before splitting [cap:SL-30] [cap:CMD-DECK-MERGE-TABLE-CELLS]', () => {
  const { show } = setup()
  try {
    done(show.edit([{ edit: 'addComment', at: table + '/B2', text: 'Estimate' }, merge]))
    const native = saved(show)
    expect(native.cell(1, 1)?.attributes).toMatchObject({ gridSpan: '2', rowSpan: '2' })
    expect(native.cell(2, 2)?.attributes).toMatchObject({ hMerge: '1', vMerge: '1' })
    expect(inspect(show)).toMatchObject({ tableGrid: { spans: ['A1:B2'] } })
    expect(inspect(show, '/B2')).toMatchObject({ tableCell: { covered: true, owner: 'A1', rowSpan: 2, columnSpan: 2 } })
    expect(inspect(show, '/A1')).toMatchObject({
      tableCell: { covered: false, owner: 'A1', rowSpan: 2, columnSpan: 2 },
    })
    const prior = done(show.save())
    expect(show.edit([{ ...merge, cells: 'B2:C3' }])).toHaveProperty('refused', 'invalid')
    expect(show.edit([write('A2', 'bad')])).toHaveProperty('refused', 'invalid')
    expect(done(show.save())).toEqual(prior)
    done(show.edit([split, write('B2', 'updated')]))
    expect(comment(show)?.place).toBe(table + '/B2')
    expect(inspect(show, '/B2')).toMatchObject({
      text: 'updated',
      tableCell: { covered: false, owner: 'B2', rowSpan: 1, columnSpan: 1 },
    })
    done(show.undo())
    expect(inspect(show)).toMatchObject({ tableGrid: { spans: ['A1:B2'] } })
  } finally {
    show.dispose()
  }
})
it('D09 splits an untouched area back into its original styled paragraphs through a snapshot and a PowerPoint package [cap:SL-30] [cap:CMD-DECK-MERGE-TABLE-CELLS]', () => {
  const { show, host } = setup()
  try {
    done(
      show.edit([
        write('A1', ''),
        write('B1', 'One\nTwo'),
        { edit: 'setTableCells', cells: 'B1', table, style: { text: { bold: true, italic: true } } },
      ]),
    )
    const original = values(show)
    done(show.edit([merge]))
    const native = saved(show)
    expect(textOf(at(native.cell(1, 1), 'a:txBody'))).toContain('OneTwo1215')
    expect(textOf(at(native.cell(1, 2), 'a:txBody'))).toBe('')
    for (const copy of [
      decks.open(done(show.save()), { context: host.context }),
      done(decks.importOffice(native.pack.save(), 'Joined.pptx', { context: host.context })),
    ]) {
      try {
        done(copy.edit([split]))
        expect(values(copy)).toEqual(original)
        const styled = saved(copy)
        expect(at(styled.cell(1, 2), 'a:txBody', 'a:p', 'a:r', 'a:rPr')?.attributes).toMatchObject({ b: '1', i: '1' })
        done(copy.undo())
        done(copy.edit([write('A1', 'Revised'), split]))
        expect(values(copy)?.slice(0, 2)).toEqual([
          ['Revised', '', 'Total'],
          ['', '', '27'],
        ])
      } finally {
        copy.dispose()
      }
    }
  } finally {
    show.dispose()
  }
})
it('D09 keeps ranges on the grid as inserted cells extend a span and rejects stale overlapping structural edits [cap:SL-29] [cap:SL-30]', () => {
  const { host, show } = setup()
  try {
    const before = host.save()
    for (const bad of [
      { edit: 'deleteTableRows', table, rows: [1, 1] },
      { edit: 'deleteTableColumns', table, columns: [1, 2, 3] },
      { ...insertRow, before: 5 },
      { ...insertColumn, before: 0 },
    ]) {
      expect(host.tries(bad)).toHaveProperty('refused', 'invalid')
    }
    expect(host.save()).toEqual(before)
    expect(bothOrders(before, [merge], [insertRow])).toMatchObject({ clash: true })
    done(
      show.edit([
        merge,
        { edit: 'insertTableRows', table, before: 2, count: 1 },
        { edit: 'insertTableColumns', table, before: 2, count: 1 },
      ]),
    )
    expect(inspect(show)).toMatchObject({ tableGrid: { spans: ['A1:C3'] } })
    done(
      show.edit([
        { edit: 'deleteTableColumns', table, columns: [1] },
        { edit: 'deleteTableRows', table, rows: [1] },
      ]),
    )
    expect(inspect(show)).toMatchObject({ tableGrid: { spans: ['A1:B2'] } })
    expect(values(show)?.[0]?.[0]).toContain('East')
    done(show.undo())
    expect(inspect(show)).toMatchObject({ tableGrid: { spans: ['A1:C3'] } })
  } finally {
    show.dispose()
  }
})
