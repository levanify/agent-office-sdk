import { drawText, layoutText, rectangle, strokeOf, type Frame, type Instruction, type TextLayout } from '@office/draw'
import { child, childrenOf, numberAt, type Element } from '@office/ooxml'
import { toPoints } from '../model/ids.ts'
import { anchorOf } from '../model/read-body.ts'
import { fillIn, readFill, type Fill } from '../model/read-fill.ts'
import { readEffects, readLine } from '../model/read-look.ts'
import { columnIds, rowIds } from '../model/table-ids.ts'
import {
  cellLook,
  ownBorder,
  sides,
  type Border,
  type CellLook,
  type SideName,
  type TableShape,
} from '../model/table-look.ts'
import { officeStyle } from '../model/office-table-style.ts'
import { stylesOf, usedStyle } from '../model/table-styles.ts'
import { styleLayers } from '../model/text-layers.ts'
import { filled, owned } from './paint-fill.ts'
import { paintingFor, textAroundFor, type PageWork } from './page-work.ts'
import { paragraphsFor } from './paragraphs.ts'
import { boxFor, hasWords, type LaidText } from './shape-text.ts'

export interface DrawnCell {
  readonly place: string
  readonly row: number
  readonly column: number
  readonly rows: number
  readonly columns: number
  readonly frame: Frame
  readonly text: LaidText
}
export interface DrawnTable {
  readonly instructions: readonly Instruction[]
  readonly cells: readonly DrawnCell[]
  readonly height: number
}
interface Cell {
  readonly element: Element
  readonly row: number
  readonly column: number
  readonly rows: number
  readonly columns: number
  readonly fill: Fill
  readonly borders: CellLook['borders']
  readonly layers: CellLook['layers']
  readonly own: (side: SideName, row: number, column: number) => Border | undefined
  readonly lay: (frame: Frame) => LaidText
  readonly needs: number
}
const points = (e: Element | undefined, name: string, usual = 0): number => toPoints(numberAt(e, name) ?? usual)

export function settingsOf(e: Element | undefined): LaidText['settings'] {
  const vert = e?.attributes['vert'] ?? 'horz'
  return {
    insets: {
      left: points(e, 'marL', 91_440),
      top: points(e, 'marT', 45_720),
      right: points(e, 'marR', 91_440),
      bottom: points(e, 'marB', 45_720),
    },
    anchor: anchorOf(e?.attributes['anchor']),
    centred: e?.attributes['anchorCtr'] === '1',
    wrap: true,
    turn: vert === 'vert270' ? 270 : vert === 'horz' ? 0 : 90,
    stacked: vert !== 'horz' && vert !== 'vert' && vert !== 'vert270',
    columns: { count: 1, gap: 0 },
    fit: 'none',
    scale: { font: 1, spacing: 0 },
    changed: false,
    rotation: 0,
    warped: false,
    cut: false,
  }
}
function readCells(
  table: Element,
  shape: TableShape,
  widths: readonly number[],
  place: string,
  work: PageWork,
): readonly Cell[] {
  const rows = rowIds(table),
    columns = columnIds(table),
    cells: Cell[] = [],
    grid = childrenOf(table, 'a:tr').map((tr) => childrenOf(tr, 'a:tc'))
  grid.forEach((line, row) => {
    line.forEach((e, column) => {
      if (e.attributes['hMerge'] === '1' || e.attributes['vMerge'] === '1' || column >= widths.length) return
      const settings = child(e, 'a:tcPr'),
        look = cellLook(shape, row, column, work.around, work.palette),
        own = fillIn(settings),
        of = place === '' ? '' : `${place}/${rows[row] ?? ''}/${columns[column] ?? ''}`
      const down = Math.max(1, Math.min(numberAt(e, 'rowSpan') ?? 1, shape.rows - row)),
        across = Math.max(1, Math.min(numberAt(e, 'gridSpan') ?? 1, widths.length - column)),
        width = widths.slice(column, column + across).reduce((a, b) => a + b, 0)
      const text = textAroundFor(work, of),
        body = child(e, 'a:txBody') ?? e,
        paragraphs = paragraphsFor(body, styleLayers(work.around, undefined, look.words), text),
        read = settingsOf(settings),
        lay = (frame: Frame): LaidText => {
          const layout: TextLayout = layoutText(paragraphs, boxFor(frame, read), work.cache)
          layout.notExact.forEach(work.note)
          return { body, paragraphs, layout, scale: read.scale, settings: read, frame, matrix: [1, 0, 0, 1, 0, 0] }
        }
      const { layout } = lay({ x: 0, y: 0, width, height: read.turn === 0 ? 0 : 10_000 }),
        corner = { row: row + down - 1, column: column + across - 1 },
        far = down === 1 && across === 1 ? look : cellLook(shape, corner.row, corner.column, work.around, work.palette)
      cells.push({
        element: e,
        row,
        column,
        rows: down,
        columns: across,
        fill: own !== undefined ? readFill(own, work.palette) : (look.fill ?? { kind: 'none' }),
        borders: {
          left: look.borders.left,
          top: look.borders.top,
          right: far.borders.right,
          bottom: far.borders.bottom,
        },
        layers: { left: look.layers.left, top: look.layers.top, right: far.layers.right, bottom: far.layers.bottom },
        own: (side, y, x) =>
          ownBorder(child(grid[y]?.[x], 'a:tcPr'), side, work.palette) ?? ownBorder(settings, side, work.palette),
        lay,
        needs: (read.turn === 0 ? layout.height : 0) + read.insets.top + read.insets.bottom,
      })
    })
  })
  return cells
}
function rowHeights(table: Element, cells: readonly Cell[]): readonly number[] {
  const heights = childrenOf(table, 'a:tr').map((tr) => points(tr, 'h'))
  for (const cell of [...cells].sort((a, b) => a.rows - b.rows)) {
    const last = cell.row + cell.rows - 1,
      now = heights.slice(cell.row, last + 1).reduce((a, b) => a + b, 0)
    if (cell.needs > now + 0.01) heights[last] = (heights[last] ?? 0) + cell.needs - now
  }
  return heights
}
const starts = (sizes: readonly number[]): readonly number[] => {
  const at = [0]
  for (const size of sizes) at.push((at.at(-1) ?? 0) + size)
  return at
}

function underSeams(
  cells: readonly Cell[],
  across: readonly number[],
  down: readonly number[],
  of: string,
): readonly Instruction[] {
  const strips: { readonly row: number; readonly from: number; readonly to: number; readonly colour: string }[] = []
  for (const { row, column, rows, columns, fill } of cells) {
    if (rows > 1 || fill.kind !== 'solid' || fill.ink.opacity < 1) continue
    const before = strips.at(-1),
      joins = before?.row === row && before.to === column && before.colour === fill.ink.colour
    if (joins) strips.pop()
    strips.push({ row, from: joins ? before.from : column, to: column + columns, colour: fill.ink.colour })
  }
  return strips
    .filter((s) => s.to - s.from > 1)
    .map((s) => ({
      kind: 'path',
      path: rectangle(
        across[s.from] ?? 0,
        down[s.row] ?? 0,
        (across[s.to] ?? 0) - (across[s.from] ?? 0),
        (down[s.row + 1] ?? 0) - (down[s.row] ?? 0),
      ),
      fill: { kind: 'solid', colour: s.colour },
      ...owned(of),
    }))
}
const ownLayer = 20
export function tableEdge(side: SideName, own: Border | undefined, base: Border | undefined, layer: number) {
  const far = side === 'left' || side === 'top' ? 0 : 1
  return {
    border: own ?? base,
    rank: (own === undefined ? layer : ownLayer) + far / 2,
    source: own !== undefined ? ('cell' as const) : base !== undefined ? ('style' as const) : ('none' as const),
  }
}
function borderLines(
  cells: readonly Cell[],
  across: readonly number[],
  down: readonly number[],
  of: string,
): readonly Instruction[] {
  const edges = new Map<string, { readonly border: Border; readonly rank: number; readonly path: string }>()
  const put = (key: string, border: Border | undefined, rank: number, path: string): void => {
    const before = edges.get(key)
    if (
      border !== undefined &&
      (before === undefined || rank > before.rank || (rank === before.rank && before.border === 'none'))
    )
      edges.set(key, { border, rank, path })
  }
  for (const c of cells)
    for (const side of sides) {
      const upright = side === 'left' || side === 'right',
        line =
          side === 'left'
            ? c.column
            : side === 'right'
              ? c.column + c.columns
              : side === 'top'
                ? c.row
                : c.row + c.rows,
        far = side === 'left' || side === 'top' ? 0 : 1
      const draw = (row: number, column: number, key: string, path: string): void => {
        const line = tableEdge(side, c.own(side, row, column), c.borders[side], c.layers[side])
        put(key, line.border, line.rank, path)
      }
      if (upright)
        for (let r = c.row; r < c.row + c.rows; r++)
          draw(r, line - far, `v${line}/${r}`, `M${across[line] ?? 0} ${down[r] ?? 0}V${down[r + 1] ?? 0}`)
      else
        for (let k = c.column; k < c.column + c.columns; k++)
          draw(line - far, k, `h${line}/${k}`, `M${across[k] ?? 0} ${down[line] ?? 0}H${across[k + 1] ?? 0}`)
    }
  return [...edges.values()].flatMap(({ border, path }) =>
    border === 'none'
      ? []
      : [{ kind: 'path', path, stroke: { ...strokeOf(border, border.ink), cap: 'square' }, ...owned(of) } as const],
  )
}
export function styleFor(table: Element, work: Pick<PageWork, 'deck' | 'note'>): Element | undefined {
  const id = usedStyle(table),
    found =
      id === undefined
        ? undefined
        : (stylesOf(work.deck).find((s) => s.attributes['styleId']?.toLowerCase() === id.toLowerCase()) ??
          officeStyle(id))
  if (id !== undefined && found === undefined)
    work.note('A table uses a style that is not in the file, so its colours and lines can be missing')
  return found
}
export function drawTable(table: Element, x: number, y: number, place: string, work: PageWork): DrawnTable {
  const settings = child(table, 'a:tblPr'),
    style = styleFor(table, work),
    widths = childrenOf(child(table, 'a:tblGrid'), 'a:gridCol').map((g) => points(g, 'w'))
  const shape: TableShape = { rows: childrenOf(table, 'a:tr').length, columns: widths.length, settings, style },
    cells = readCells(table, shape, widths, place, work),
    across = starts(widths).map((n) => n + x),
    heights = rowHeights(table, cells),
    down = starts(heights).map((n) => n + y)
  const painting = paintingFor(work, place),
    out: Instruction[] = [],
    drawn: DrawnCell[] = [],
    whole: Frame = { x, y, width: (across.at(-1) ?? x) - x, height: (down.at(-1) ?? y) - y },
    behind = fillIn(settings) ?? fillIn(child(child(style, 'a:tblBg'), 'a:fill'))
  if (behind !== undefined)
    out.push(
      ...filled(
        rectangle(whole.x, whole.y, whole.width, whole.height),
        whole,
        readFill(behind, work.palette),
        0,
        painting,
      ),
    )
  readEffects(settings, work.palette).notes.forEach(work.note)
  if (readEffects(settings, work.palette).shadow !== undefined) work.note('The shadow of a table is not drawn')
  out.push(...underSeams(cells, across, down, place))
  const words: Instruction[] = [],
    slanted: Instruction[] = []
  for (const cell of cells) {
    const left = across[cell.column] ?? x,
      top = down[cell.row] ?? y,
      frame: Frame = {
        x: left,
        y: top,
        width: (across[cell.column + cell.columns] ?? left) - left,
        height: (down[cell.row + cell.rows] ?? top) - top,
      },
      text = cell.lay(frame),
      tcPr = child(cell.element, 'a:tcPr')
    const at = place === '' ? '' : `${place}/${rowIds(table)[cell.row] ?? ''}/${columnIds(table)[cell.column] ?? ''}`
    out.push(
      ...filled(rectangle(frame.x, frame.y, frame.width, frame.height), frame, cell.fill, 0, { ...painting, of: at }),
    )
    if (hasWords(text.paragraphs)) words.push(...drawText(text.layout))
    for (const [name, path] of [
      ['a:lnTlToBr', `M${left} ${top}L${left + frame.width} ${top + frame.height}`],
      ['a:lnBlToTr', `M${left} ${top + frame.height}L${left + frame.width} ${top}`],
    ] as const) {
      const e = child(tcPr, name),
        line = e === undefined ? undefined : readLine(e, work.palette)
      if (line !== undefined) slanted.push({ kind: 'path', path, stroke: strokeOf(line, line.ink), ...owned(at) })
    }
    if (text.settings.stacked) work.note('Text with upright letters in a column is drawn turned')
    drawn.push({ place: at, row: cell.row, column: cell.column, rows: cell.rows, columns: cell.columns, frame, text })
  }
  return {
    instructions: [...out, ...slanted, ...borderLines(cells, across, down, place), ...words],
    cells: drawn,
    height: whole.height,
  }
}
