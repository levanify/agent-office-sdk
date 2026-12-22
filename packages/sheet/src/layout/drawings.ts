import { addAll } from '../model/extremes.ts'
import {
  canDraw,
  drawChart,
  drawText,
  layoutText,
  nameForAll,
  openChart,
  openNewerText,
  plainParagraph,
  rectangle,
  savedNumbersOnly,
  type ChartTarget,
  type Frame,
  type Instruction,
} from '@office/draw'
import { textOfBytes } from '@office/ooxml'
import { chartTheme, freshChart, heldChart, oldCells } from '../calculator/chart-cells.ts'
import { isLoose, type Drawing } from '../model/sheet-parts.ts'
import { drawnPicture } from './picture-looks.ts'
import { shapePicture } from './shapes.ts'
import type { SheetMetrics } from './sheet-metrics.ts'

const unitsPerPoint = 12_700
export function frameOfDrawing({ anchor }: Drawing, { sheet, rows, columns }: SheetMetrics): Frame | undefined {
  const within = isLoose(anchor)
    ? (offset: number): number => offset
    : (offset: number, size: number): number => Math.min(size, offset)
  const corner = (at: Drawing['anchor']['from']): { readonly x: number; readonly y: number } | undefined => {
    const row = sheet.rows.positionOf(at.row),
      column = sheet.columns.positionOf(at.column)
    return row === undefined || column === undefined
      ? undefined
      : {
          x: columns.start(column) + within(at.right / unitsPerPoint, columns.size(column)),
          y: rows.start(row) + within(at.down / unitsPerPoint, rows.size(row)),
        }
  }
  const from = corner(anchor.from),
    to = anchor.to === undefined ? undefined : corner(anchor.to)
  if (from === undefined || (anchor.to !== undefined && to === undefined)) return undefined
  return {
    ...from,
    width: to === undefined ? (anchor.width ?? 0) / unitsPerPoint : to.x - from.x,
    height: to === undefined ? (anchor.height ?? 0) / unitsPerPoint : to.y - from.y,
  }
}
export interface DrawnDrawings {
  readonly instructions: readonly Instruction[]
  readonly notExact: readonly string[]
}
export interface DrawnObject extends DrawnDrawings {
  readonly targets?: readonly ChartTarget[]
  readonly readsCells: boolean
  readonly chartKey?: string
}
const nameIn = ({ name }: Drawing, otherwise: string): string => (name === '' ? otherwise : nameForAll(name))
const newerPart = (drawing: Drawing): string | undefined =>
  drawing.kind === 'kept' ? /<cx:chart [^>]*r:id="chartEx:([^"]+)"/.exec(drawing.kept ?? '')?.[1] : undefined
const isChart = (drawing: Drawing): boolean => drawing.kind === 'chart' || newerPart(drawing) !== undefined
function newerPicture(
  drawing: Drawing,
  path: string,
  { width, height }: Frame,
  { book, looks }: SheetMetrics,
): DrawnObject | string {
  const bytes = book.keptPart(path),
    opened =
      bytes === undefined ? { kind: 'kept' as const, why: 'Its file is not there' } : openNewerText(textOfBytes(bytes))
  if (opened.kind === 'kept') return opened.why.slice(0, 1).toLowerCase() + opened.why.slice(1)
  const { instructions, notExact } = drawChart(
      opened.chart,
      { x: 0, y: 0, width, height },
      looks.fonts,
      chartTheme(book),
    ),
    name = nameIn(drawing, 'A chart')
  return {
    readsCells: true,
    instructions,
    notExact: [...notExact.map((n) => `${name}: ${n}`), `${name} is of a newer kind. ${savedNumbersOnly}`],
  }
}
export const drawnObject = (
  drawing: Drawing,
  frame: Frame,
  metrics: SheetMetrics,
  previous: DrawnObject | undefined,
): DrawnObject | string =>
  isChart(drawing)
    ? chartPicture(drawing, frame, metrics, previous)
    : (shapePicture(drawing, frame, metrics, nameIn(drawing, 'A shape')) ?? '')
function chartPicture(
  drawing: Drawing,
  frame: Frame,
  metrics: SheetMetrics,
  previous: DrawnObject | undefined,
): DrawnObject | string {
  const path = newerPart(drawing),
    { width, height } = frame,
    { book, looks } = metrics
  if (path !== undefined) return newerPicture(drawing, path, frame, metrics)
  const held = heldChart(drawing)
  if (held === undefined) return 'it is of a newer kind'
  const { files, broken } = freshChart(book, held),
    opened = openChart(files),
    name = nameIn(drawing, 'A chart')
  if (opened.kind === 'kept') return opened.why.slice(0, 1).toLowerCase() + opened.why.slice(1)
  const old = oldCells(book, files)
  const { major, minor, colours } = book.theme
  const chartKey = JSON.stringify([files.xml, files.overlay, major, minor, colours, broken, old])
  if (previous?.chartKey === chartKey) return previous
  const { instructions, notExact, targets } = drawChart(
    opened.chart,
    { x: 0, y: 0, width, height },
    looks.fonts,
    chartTheme(book),
    'sheet',
  )
  return {
    chartKey,
    readsCells: true,
    targets,
    instructions,
    notExact: [
      ...notExact.map((n) => `${name}: ${n}`),
      ...(broken === undefined ? [] : [`${name} has cells that it cannot show. ${broken}`]),
      ...(old === 0 ? [] : [`${name} shows ${old} numbers that are missing or may be out of date`]),
    ],
  }
}
export const isLeftOut = ({ kept }: Drawing): boolean =>
  kept !== undefined &&
  /\shidden="(?:1|true)"/.test(/<xdr:cNvPr [^>]*>/.exec(kept)?.[0] ?? '') &&
  !kept.includes('a14:compatExt')
export function drawDrawings(metrics: SheetMetrics, seen: Frame): DrawnDrawings {
  const instructions: Instruction[] = [],
    notExact: string[] = []
  for (const drawing of metrics.sheet.parts.drawings) {
    if (isLeftOut(drawing)) continue
    const frame = frameOfDrawing(drawing, metrics)
    if (
      frame === undefined ||
      frame.width < 0 ||
      frame.height < 0 ||
      frame.width + frame.height <= 0 ||
      frame.x > seen.x + seen.width ||
      frame.x + frame.width < seen.x ||
      frame.y > seen.y + seen.height ||
      frame.y + frame.height < seen.y
    )
      continue
    const drawn = drawing.kind === 'picture' ? '' : metrics.objects.of(drawing, frame)
    if (typeof drawn !== 'string') {
      instructions.push({
        kind: 'group',
        matrix: [1, 0, 0, 1, frame.x, frame.y],
        inside: drawn.instructions,
        of: drawing.id,
      })
      addAll(notExact, drawn.notExact)
      continue
    }
    if (drawing.kind !== 'chart' && drawing.part !== undefined && canDraw(metrics.book.keptPart(drawing.part))) {
      const look = metrics.pictureLooks.of(drawing, () => chartTheme(metrics.book))
      instructions.push(drawnPicture(drawing.part, frame, look, drawing.id))
      addAll(notExact, look.notes)
      continue
    }
    const name = nameIn(drawing, 'A drawing')
    notExact.push(
      drawn === ''
        ? `${name} is a ${drawing.kind === 'picture' ? 'picture of an unknown kind' : 'drawing'} that is shown as an empty frame`
        : `${name} is a chart that is shown as an empty frame, because ${drawn}`,
    )
    instructions.push({
      kind: 'path',
      path: rectangle(frame.x, frame.y, frame.width, frame.height),
      fill: { kind: 'solid', colour: '#F5F5F5' },
      stroke: { colour: '#BFBFBF', width: 0.75 },
      of: drawing.id,
    })
    instructions.push({
      kind: 'clip',
      path: rectangle(frame.x, frame.y, frame.width, frame.height),
      inside: drawText(
        layoutText(
          [
            plainParagraph(
              [
                {
                  text: name,
                  font: { family: 'Arial', bold: false, italic: false },
                  size: 9,
                  colour: '#595959',
                  of: drawing.id,
                },
              ],
              { align: 'center' },
            ),
          ],
          { frame, wrap: true, anchor: 'middle' },
          metrics.looks.fonts,
        ),
      ),
    })
  }
  return { instructions, notExact }
}
