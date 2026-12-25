import {
  canDraw,
  drawPlainShape,
  lying,
  matrixOf,
  placedIn,
  transformIn,
  type Frame,
  type Instruction,
  type Placement,
} from '@office/draw'
import { attribute, child, elementsOf, everyElement, readXml, type Element } from '@office/ooxml'
import { chartTheme, linksCells, plottedBy } from '../calculator/chart-cells.ts'
import { shownValue } from '../model/cell.ts'
import type { Drawing } from '../model/sheet-parts.ts'
import { contentOf } from './cell-content.ts'
import { lookIn } from './picture-looks.ts'
import type { SheetMetrics } from './sheet-metrics.ts'
import { shapeText } from './shape-text.ts'

export interface ShapePicture {
  readonly instructions: readonly Instruction[]
  readonly notExact: readonly string[]
  readonly readsCells: boolean
}
const drawn: ReadonlySet<string> = new Set(['xdr:sp', 'xdr:cxnSp', 'xdr:grpSp'])
function shapeIn(kept: string): Element | undefined {
  const anchor = [...everyElement(readXml(kept))].find((e) => /^xdr:\w+Anchor$/.test(e.name)),
    inside = anchor === undefined ? [] : elementsOf(anchor)
  return [...inside, ...inside.flatMap((e) => elementsOf(child(e, 'mc:Choice') ?? { ...e, children: [] }))].find((e) =>
    drawn.has(e.name),
  )
}
interface Linked {
  readonly text: string
  readonly old: boolean
}
function linkedText(link: string, { book, sheet, looks }: SheetMetrics): Linked | undefined {
  const [place] = plottedBy(book, linksCells(link, book, sheet)) ?? []
  if (place === undefined) return undefined
  const row = place.sheet.rows.keyAt(place.box.fromRow),
    column = place.sheet.columns.keyAt(place.box.fromColumn),
    cell = row === undefined || column === undefined ? undefined : place.sheet.cell(row, column),
    state = cell?.formula === undefined ? undefined : (cell.result?.state ?? 'missing')
  return {
    text:
      cell === undefined
        ? ''
        : contentOf(shownValue(cell), looks, book.style(cell.style).numberFormat, undefined, { zeros: true }).shown
            .text,
    old: state === 'may_be_old' || state === 'out_of_date' || state === 'missing',
  }
}
function pictureAt(
  picture: Element,
  at: Placement,
  { book }: SheetMetrics,
  note: (text: string) => void,
): readonly Instruction[] {
  const said = attribute(child(child(picture, 'xdr:blipFill'), 'a:blip'), 'r:embed') ?? '',
    media = said.slice(said.indexOf(':') + 1),
    { width, height } = at
  if (!said.startsWith('image:') || !canDraw(book.keptPart(media))) {
    note('A picture in a group is of an unknown kind and is not drawn')
    return []
  }
  const { look, notes } = lookIn(picture, chartTheme(book))
  for (const text of notes) note(text)
  return [
    {
      kind: 'group',
      matrix: matrixOf(at),
      inside: [{ kind: 'picture', media, frame: { x: 0, y: 0, width, height }, ...look }],
    },
  ]
}
export function shapePicture(
  { kept }: Drawing,
  { width, height }: Frame,
  metrics: SheetMetrics,
  name: string,
): ShapePicture | undefined {
  const shape = kept === undefined || kept.includes('a14:compatExt') ? undefined : shapeIn(kept)
  if (shape === undefined) return undefined
  const notes = new Set<string>(),
    note = (text: string): void => {
      notes.add(`${name}: ${text}`)
    },
    theme = chartTheme(metrics.book),
    { fonts } = metrics.looks
  const turnedBox = placedIn(transformIn(shape), { x: 0, y: 0, width, height }),
    at = lying(turnedBox.rotation)
      ? { ...turnedBox, x: (width - height) / 2, y: (height - width) / 2, width: height, height: width }
      : turnedBox
  let readsCells = false
  const textOfCell = (e: Element): string | undefined => {
    const link = attribute(e, 'textlink') ?? ''
    if (link === '') return undefined
    readsCells = true
    const linked = linkedText(link, metrics)
    if (linked === undefined)
      note('It shows the text that was saved with it, because the cell that gives its text cannot be read')
    if (linked?.old === true) note('It shows a cell whose result is missing or may be out of date')
    return linked?.text
  }
  const instructions = drawPlainShape(shape, at, {
    theme,
    note,
    words: (e, frame) => shapeText(e, frame, { theme, fonts, note, linked: textOfCell(e) }),
    picture: (e, place) => pictureAt(e, place, metrics, note),
  })
  return { instructions, notExact: [...notes], readsCells }
}
