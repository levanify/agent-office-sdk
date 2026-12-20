import { isRefusal, record, refuse, type Refusal } from '@office/core'
import { addedChart, chartFiles, ChartMade, ChartSeat, ChartShelf, drawChart, openChart, plainTheme, shelfContext, type Chart, type DrawnChart, type FontBook } from '@office/draw'
import { z } from 'zod'
import { ancestry, origin, type BoardReader } from '../model/frame.ts'
import { objectId } from '../model/spatial-index.ts'
import type { Viewport } from '../model/viewport.ts'

const corner = record({ row: z.string(), column: z.string() })
const missing = () => refuse('deleted', 'Choose an existing board table and both corners')
const invalid = () => refuse('invalid', 'Choose a representable table region and cell range')

function locate(state: BoardReader | undefined, id: string) {
  const key = objectId.safeParse(id)
  if (state === undefined || !key.success) return missing()
  const chain = ancestry(state, key.data)
  if (isRefusal(chain)) return chain
  if (chain.some(frame => frame.hidden)) return refuse('not_allowed', 'Choose a visible table')
  const frame = chain.at(-1)
  if (frame?.matrix === undefined) return missing()
  return { frame, table: frame.matrix, world: { ...origin(chain), width: frame.width, height: frame.height } }
}

export function range(state: BoardReader | undefined, id: string, first: z.input<typeof corner>, last: z.input<typeof corner>) {
  const result = locate(state, id)
  if (isRefusal(result)) return result
  const start = corner.safeParse(first), end = corner.safeParse(last)
  if (!start.success || !end.success) return invalid()
  const { table, world } = result
  const left = table.columns.findIndex(c => c.id === start.data.column), right = table.columns.findIndex(c => c.id === end.data.column)
  const top = table.rows.findIndex(r => r.id === start.data.row), bottom = table.rows.findIndex(r => r.id === end.data.row)
  if (Math.min(left, right, top, bottom) < 0) return missing()
  if (top > bottom || left > right) return invalid()
  const selected: { readonly x: number; readonly width: number; readonly column: string; readonly index: number }[] = []
  let { x, y } = world
  for (const [index, column] of table.columns.entries()) {
    if (x + column.width <= x) return invalid()
    if (index >= left && index <= right) selected.push({ x, width: column.width, column: column.id, index })
    x += column.width
  }
  const rows = []
  for (const [index, row] of table.rows.entries()) {
    if (y + row.height <= y) return invalid()
    if (index >= top && index <= bottom) rows.push(selected.map(cell => ({
      row: row.id, column: cell.column, value: row.cells[cell.index] ?? null,
      x: cell.x, y, width: cell.width, height: row.height,
    })))
    y += row.height
  }
  return rows
}

interface Session { readonly reader: BoardReader | undefined; readonly revision: number }
interface Rectangle { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
export interface BoardChart { readonly world: Rectangle; readonly pixels: Rectangle; readonly chart: Chart; readonly drawing: DrawnChart }
export function chart(session: Session, revision: number, id: string, camera: Viewport, fonts: FontBook): BoardChart | Refusal {
  if (revision !== session.revision) return refuse('changed_since', 'Refresh the chart at the current board revision')
  const result = locate(session.reader, id)
  if (isRefusal(result)) return result
  const { frame, table, world } = result
  const plot = table.plot
  if (plot === undefined) return refuse('deleted', 'Select chart columns on this table')
  const labels = table.columns.findIndex(c => c.id === plot.labels), values = table.columns.findIndex(c => c.id === plot.values)
  const from = camera.project({ space: 'world', x: world.x, y: world.y })
  const to = camera.project({ space: 'world', x: world.x + world.width, y: world.y + world.height })
  if (isRefusal(from) || isRefusal(to)) return invalid()
  const pixels = { x: from.x, y: from.y, width: to.x - from.x, height: to.y - from.y }
  if (!Number.isFinite(pixels.width) || !Number.isFinite(pixels.height) || pixels.width <= 0 || pixels.height <= 0) return invalid()
  const spec = ChartMade.safeParse({
    kind: plot.kind, title: frame.label, data: {
      labels: table.rows.map(row => row.cells[labels]),
      series: [{ name: table.columns[values]?.label, values: table.rows.map(row => row.cells[values]) }],
    },
  })
  if (!spec.success) return refuse('invalid', 'Use chart labels and a title of at most 2000 characters')
  const seat = ChartSeat.parse({ at: frame.id, within: frame.parent ?? 'board', name: frame.label, ...world })
  const made = addedChart(new ChartShelf(), seat, spec.data, shelfContext())
  if (isRefusal(made)) return refuse('invalid', made.message)
  const opened = openChart(chartFiles(made.chart))
  if (opened.kind !== 'editable') return refuse('unsupported', opened.why)
  return { world, pixels, chart: opened.chart, drawing: drawChart(opened.chart, pixels, fonts, plainTheme()) }
}
