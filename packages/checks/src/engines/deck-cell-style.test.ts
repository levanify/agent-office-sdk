import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { loadFonts, type Instruction } from '@office/draw'
import { at, childrenOf, checkPackage, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { TryDeck } from '../decks/try-deck.ts'
import { bothOrders } from '../decks/two-authors.ts'

const table = 'Slide 1/Items'
const style = 'Medium Style 2 - Accent 1'
const layout = { edit: 'setTableLayout' as const, table, style, columnWidths: [150, 120], rowHeights: [45, 60] }
const rule = { colour: '#CC1122', width: 3 }
const margins = { left: 8, right: 9, top: 5, bottom: 6 }
const text = { font: 'Arial', size: 16, colour: '#123456', bold: true, italic: true }
const format = {
  edit: 'setTableCells' as const,
  table,
  cells: 'A2',
  style: { anchor: 'bottom' as const, margins, text, fill: '#DDF0FF' },
}
const across = { edit: 'setTableCells' as const, table, cells: 'B2', style: { borders: { left: rule } } }
const direct = { kind: 'line', source: 'cell', ...rule }
const appearance = {
  style,
  fill: { kind: 'solid', source: 'cell', colour: '#DDF0FF' },
  anchor: 'bottom',
  margins,
  runs: [{ text: 'June', ...text }],
  borders: { right: [direct] },
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Show = ReturnType<typeof decks.open>
function setup() {
  const host = new TryDeck()
  host.does(
    { edit: 'addSlide', layout: 'Blank' },
    {
      edit: 'addTable',
      name: 'Items',
      slide: 'Slide 1',
      position: { x: 40, y: 70, width: 270, height: 135 },
      content: [
        ['Month', 'Price'],
        ['June', '32'],
        ['July', '56'],
      ],
    },
  )
  return { host, show: decks.open(host.save(), { context: host.context }) }
}
const inspect = (show: Show, cell: string) =>
  done(show.read({ what: 'object', place: table + '/' + cell })).objects?.[0]
function saved(show: Show) {
  const pack = OfficePackage.open(done(show.exportOffice()).bytes)
  expect(checkPackage(pack)).toEqual([])
  const slide = pack.xml(pack.paths.find((p) => /^ppt\/slides\/[^/]+\.xml$/.test(p)) ?? '')
  if (!slide) throw new Error('Missing slide')
  const grid = [...everyElement(slide)].find((n) => n.name === 'a:tbl')
  const line = childrenOf(grid, 'a:tr')[1]
  const [left, right] = childrenOf(line, 'a:tc')
  expect(line?.attributes['h']).toBe('762000')
  expect(at(grid, 'a:tblGrid', 'a:gridCol')?.attributes['w']).toBe('1905000')
  expect(at(left, 'a:tcPr')?.attributes).toMatchObject({
    anchor: 'b',
    marL: '101600',
    marR: '114300',
    marT: '63500',
    marB: '76200',
  })
  expect(at(left, 'a:txBody', 'a:p', 'a:r', 'a:rPr')?.attributes).toMatchObject({ sz: '1600', b: '1', i: '1' })
  for (const edge of [at(left, 'a:tcPr', 'a:lnR'), at(right, 'a:tcPr', 'a:lnL')]) {
    expect(edge?.attributes['w']).toBe('38100')
    expect(at(edge, 'a:solidFill', 'a:srgbClr')?.attributes['val']).toBe('CC1122')
  }
  return pack.save()
}
const flatten = (items: readonly Instruction[]): readonly Instruction[] =>
  items.flatMap((item) => ('inside' in item ? flatten(item.inside) : [item]))
it('D09 resolves inherited table and cell styling with the same saved line on both sides of an edited edge [cap:SL-31] [cap:CMD-DECK-SET-TABLE-LAYOUT] [cap:CMD-DECK-SET-TABLE-CELLS]', async () => {
  const { host, show } = setup()
  try {
    done(show.edit([layout, format, across]))
    const bytes = saved(show)
    expect(inspect(show, 'A2')).toMatchObject({ tableCell: { appearance } })
    expect(inspect(show, 'B2')).toMatchObject({ tableCell: { appearance: { style, borders: { left: [direct] } } } })
    expect(inspect(show, 'A1')).toMatchObject({
      tableCell: {
        appearance: { style, fill: { kind: 'solid', source: 'style' }, runs: [{ text: 'Month', bold: true }] },
      },
    })
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
    for (const copy of [
      decks.open(done(show.save()), { context: host.context }),
      done(decks.importOffice(bytes, 'Result.pptx', { context: host.context })),
    ]) {
      try {
        expect(done(copy.read({ what: 'content', place: table + '/A2' })).text).toMatchObject([
          { tableCell: { appearance } },
        ])
        const drawn = flatten(done(copy.pages(fonts)).page(0)?.instructions ?? [])
        expect(drawn.filter((i) => i.kind === 'path' && i.stroke?.colour === '#CC1122')).toMatchObject([
          { path: 'M190 115V175', stroke: { width: 3 } },
        ])
        saved(copy)
      } finally {
        copy.dispose()
      }
    }
    done(show.undo())
    expect(inspect(show, 'A2')).not.toMatchObject({ tableCell: { appearance } })
    done(show.redo())
    expect(inspect(show, 'A2')).toMatchObject({ tableCell: { appearance } })
  } finally {
    show.dispose()
  }
})
it('D09 resolves each segment of a merged table border and reads the visible owner from the covered address [cap:SL-31]', () => {
  const { show } = setup()
  try {
    const blue = { colour: '#0022CC', width: 2 }
    done(
      show.edit([
        { edit: 'mergeTableCells', table, cells: 'A1:B1', merge: true },
        { edit: 'setTableCells', table, cells: 'A1', style: { borders: { bottom: blue } } },
        { edit: 'setTableCells', table, cells: 'B2', style: { borders: { top: rule } } },
      ]),
    )
    const border = { bottom: [{ kind: 'line', source: 'cell', ...blue }, direct] }
    for (const cell of ['A1', 'B1'])
      expect(inspect(show, cell)).toMatchObject({ tableCell: { owner: 'A1', appearance: { borders: border } } })
    done(show.edit([{ edit: 'setTableCells', table, cells: 'A2', style: { borders: { top: 'none' } } }]))
    expect(inspect(show, 'A1')).toMatchObject({
      tableCell: { appearance: { borders: { bottom: [{ kind: 'none', source: 'cell' }, direct] } } },
    })
  } finally {
    show.dispose()
  }
})
it('D09 leaves cell overrides intact after changing a table theme and rejects invalid margins or stale grid edits [cap:SL-31]', () => {
  const { show, host } = setup()
  try {
    const before = host.save()
    expect(host.tries({ ...format, style: { margins: { left: -1 } } })).toHaveProperty('refused', 'invalid')
    expect(host.tries({ ...layout, columnWidths: [30, 90, 30] })).toHaveProperty('refused', 'invalid')
    expect(host.save()).toEqual(before)
    expect(bothOrders(before, [format], [layout])).toMatchObject({ clash: true })
    const next = 'Light Style 1 - Accent 2'
    done(show.edit([layout, format, across, { edit: 'setTableLayout', table, style: next, headingRow: false }]))
    expect(inspect(show, 'A2')).toMatchObject({ tableCell: { appearance: { ...appearance, style: next } } })
    expect(inspect(show, 'A1')).toMatchObject({ tableCell: { appearance: { runs: [{ bold: false }] } } })
  } finally {
    show.dispose()
  }
})
