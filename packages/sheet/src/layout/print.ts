import { attempt } from '@office/ooxml'
import { Result } from 'effect'
import { addAll } from '../model/extremes.ts'
import {
  drawText,
  layoutText,
  mayOpen,
  plainParagraph,
  rectangle,
  type FontBook,
  type Instruction,
  type PageDrawing,
  type Pages,
  type Paragraph,
} from '@office/draw'
import { columnLetters, type Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { FormulaAnswers } from '../calculator/formula-answers.ts'
import { headerParts } from './header-text.ts'
import type { Lines } from './lines.ts'
import { pagesFor, scaleThatFits, TooMuchToDraw, type Repeated, type SheetPage, type Span } from './page-breaks.ts'
import { papers } from './paper.data.ts'
import { pictureTypes } from './picture-types.data.ts'
import { PrintWarnings } from './print-warnings.ts'
import { printAreas } from './print-area.ts'
import type { Asker } from './rules.ts'
import { SheetMetrics } from './sheet-metrics.ts'
import { paneInstructions, paneNotes } from './view.ts'

export interface PrintOptions {
  readonly fonts: FontBook
  readonly sheets?: readonly SheetId[] | undefined
  readonly ask?: Asker | undefined
  readonly title?: string | undefined
  readonly date?: string | undefined
  readonly time?: string | undefined
}
interface Planned {
  readonly metrics: SheetMetrics
  readonly shown: SheetPage
  readonly scale: number
  readonly repeated: Repeated
  readonly width: number
  readonly height: number
  readonly number: number
}
const inch = 72,
  headingHeight = 15,
  gridInk = '#000000'

export const sheetPagesFrom = (book: WorkbookReader, options: PrintOptions): Result.Result<Pages, TooMuchToDraw> =>
  attempt(() => pagesPlanned(book, options), TooMuchToDraw)
export const sheetPages = (book: WorkbookReader, options: PrintOptions): Pages =>
  Result.getOrThrow(sheetPagesFrom(book, options))
function pagesPlanned(book: WorkbookReader, options: PrintOptions): Pages {
  const wanted = book.sheets.filter((s) =>
      options.sheets === undefined ? s.visibility === 'visible' : options.sheets.includes(s.id),
    ),
    planned: Planned[] = []
  const ask = options.ask ?? new FormulaAnswers(book).ask
  for (const sheet of wanted)
    for (const page of planSheet(book, sheet, { ...options, ask }))
      planned.push({ ...page, number: planned.length + 1 })
  return {
    count: planned.length,
    page: (index) => {
      const found = planned[index]
      return found === undefined ? undefined : drawPage(book, found, planned.length, options)
    },
    media: (path) => {
      const bytes = book.keptPart(path)
      return bytes === undefined
        ? undefined
        : {
            bytes,
            type: pictureTypes.get(path.slice(path.lastIndexOf('.') + 1).toLowerCase()) ?? 'application/octet-stream',
          }
    },
  }
}
const roomOf = (
  { width, height }: { readonly width: number; readonly height: number },
  { parts: { page } }: SheetReader,
): { readonly width: number; readonly height: number } => ({
  width: Math.max(36, width - (page.margins.left + page.margins.right) * inch),
  height: Math.max(36, height - (page.margins.top + page.margins.bottom) * inch),
})
const headingsOf = (metrics: SheetMetrics): { readonly width: number; readonly height: number } =>
  metrics.sheet.parts.page.headings
    ? { width: metrics.digit * 0.75 * 5, height: headingHeight }
    : { width: 0, height: 0 }

function planSheet(
  book: WorkbookReader,
  sheet: SheetReader,
  { fonts, ask }: PrintOptions,
): readonly Omit<Planned, 'number'>[] {
  const { page } = sheet.parts,
    paper = papers.get(page.paper) ?? papers.get(9) ?? [595.28, 841.89],
    [width, height] = page.landscape ? [paper[1], paper[0]] : paper,
    metrics = new SheetMetrics(book, sheet, fonts, ask),
    { rows, columns } = metrics
  const box = (area: typeof page.repeatRows): Box | undefined => (area === undefined ? undefined : boxIn(sheet, area)),
    titleRows = box(page.repeatRows),
    titleColumns = box(page.repeatColumns)
  const repeated = {
    rows: titleRows === undefined ? undefined : { from: titleRows.fromRow, to: titleRows.toRow },
    columns: titleColumns === undefined ? undefined : { from: titleColumns.fromColumn, to: titleColumns.toColumn },
  }
  const room = roomOf({ width, height }, sheet),
    headings = headingsOf(metrics),
    fits = page.fitWide !== undefined || page.fitTall !== undefined
  const after = <Key>(keys: readonly Key[], positionOf: (key: Key) => number | undefined): ReadonlySet<number> =>
    new Set(
      fits
        ? []
        : keys.flatMap((key) => {
            const at = positionOf(key)
            return at === undefined ? [] : [at + 1]
          }),
    )
  const breaks = {
    rows: after(page.rowBreaks, sheet.rows.positionOf),
    columns: after(page.columnBreaks, sheet.columns.positionOf),
  }
  return printAreas(metrics).flatMap((area) => {
    const inside = (scale: number): { readonly width: number; readonly height: number } => ({
      width: room.width - headings.width * scale,
      height: room.height - headings.height * scale,
    })
    const scale = fits ? scaleThatFits(area, page, rows, columns, inside(1), repeated) : (page.scale ?? 100) / 100
    return pagesFor(area, page, rows, columns, inside(scale), scale, repeated, breaks).map((shown) => ({
      metrics,
      shown,
      scale,
      repeated,
      width,
      height,
    }))
  })
}
const shownIn = (lines: Lines, { from, to }: Span): readonly number[] => lines.between(lines.start(from), lines.end(to))
const longOf = (lines: Lines, { from, to }: Span): number => lines.end(to) - lines.start(from)

function drawPage(
  book: WorkbookReader,
  { metrics, shown, scale, repeated, width, height, number }: Planned,
  pages: number,
  options: PrintOptions,
): PageDrawing {
  const { sheet, rows, columns } = metrics,
    { page } = sheet.parts,
    { margins } = page,
    room = roomOf({ width, height }, sheet),
    headings = headingsOf(metrics),
    notes = new Set<string>()
  const warnings = new PrintWarnings()
  const down = [
      ...(repeated.rows !== undefined && shown.rows.from > repeated.rows.to ? [repeated.rows] : []),
      shown.rows,
    ],
    across = [
      ...(repeated.columns !== undefined && shown.columns.from > repeated.columns.to ? [repeated.columns] : []),
      shown.columns,
    ]
  const wide = across.reduce((sum, s) => sum + longOf(columns, s), headings.width),
    high = down.reduce((sum, s) => sum + longOf(rows, s), headings.height)
  const left = margins.left * inch + (page.centredAcross ? Math.max(0, (room.width - wide * scale) / 2) : 0),
    top = margins.top * inch + (page.centredDown ? Math.max(0, (room.height - high * scale) / 2) : 0),
    cells: Instruction[] = []
  let y = headings.height
  for (const d of down) {
    let x = headings.width
    for (const a of across) {
      const size = { width: longOf(columns, a), height: longOf(rows, d) },
        part = { rows: shownIn(rows, d), columns: shownIn(columns, a) }
      cells.push({
        kind: 'clip',
        path: rectangle(x - 1.5, y - 1.5, size.width + 3, size.height + 3),
        inside: [
          {
            kind: 'group',
            matrix: [1, 0, 0, 1, x - columns.start(a.from), y - rows.start(d.from)],
            inside: [
              ...paneInstructions(metrics, part, { gridLines: page.gridLines ? gridInk : undefined }),
              ...linksOn(metrics, d, a),
            ],
          },
        ],
      })
      warnings.inspect(metrics, part)
      for (const note of paneNotes(metrics, part)) notes.add(note)
      x += size.width
    }
    y += longOf(rows, d)
  }
  if (page.gridLines)
    cells.push({
      kind: 'path',
      path: `M${headings.width} ${headings.height}H${wide}M${headings.width} ${headings.height}V${high}`,
      stroke: { colour: gridInk, width: 0.5 },
    })
  if (page.headings) addAll(cells, headingInstructions(metrics, across, down, headings))
  const usual = { family: book.style(0).font.name, size: book.style(0).font.size },
    facts = {
      page: number,
      pages,
      sheet: sheet.name,
      file: options.title ?? book.title,
      date: options.date ?? '',
      time: options.time ?? '',
    },
    band = { x: margins.left * inch, width: room.width },
    words: Instruction[] = []
  for (const [text, place] of [
    [page.header, 'header'],
    [page.footer, 'footer'],
  ] as const) {
    if (text === undefined || text === '') continue
    const parts = headerParts(text, usual, facts, scale)
    if (parts.picture) notes.add(`The picture in the ${place} is left out`)
    const write = (paragraphs: readonly Paragraph[]): readonly Instruction[] =>
      paragraphs.length === 0
        ? []
        : drawText(
            layoutText(
              paragraphs,
              {
                frame:
                  place === 'header'
                    ? { ...band, y: margins.header * inch, height: 0 }
                    : { ...band, y: 0, height: height - margins.footer * inch },
                wrap: true,
                anchor: place === 'header' ? 'top' : 'bottom',
              },
              options.fonts,
            ),
          )
    addAll(words, [...write(parts.left), ...write(parts.center), ...write(parts.right)])
  }
  const below =
    Math.min(margins.bottom, page.footer === undefined || page.footer === '' ? margins.bottom : margins.footer) * inch
  return warnings.page(
    {
      title: sheet.name,
      width,
      height,
      instructions: [{ kind: 'group', matrix: [scale, 0, 0, scale, left, top], inside: cells }, ...words],
      notExact: [...notes],
    },
    options.fonts,
    below,
  )
}
function linksOn({ sheet, frameOf }: SheetMetrics, rows: Span, columns: Span): readonly Instruction[] {
  return sheet.parts.links.flatMap((link): readonly Instruction[] => {
    const box = link.inside || !mayOpen(link.to) ? undefined : boxIn(sheet, link.area)
    if (box === undefined) return []
    const shown = {
      fromRow: Math.max(box.fromRow, rows.from),
      toRow: Math.min(box.toRow, rows.to),
      fromColumn: Math.max(box.fromColumn, columns.from),
      toColumn: Math.min(box.toColumn, columns.to),
    }
    return shown.fromRow > shown.toRow || shown.fromColumn > shown.toColumn
      ? []
      : [{ kind: 'link', frame: frameOf(shown), to: link.to }]
  })
}
function headingInstructions(
  metrics: SheetMetrics,
  across: readonly Span[],
  down: readonly Span[],
  size: { readonly width: number; readonly height: number },
): readonly Instruction[] {
  const { rows, columns, looks, book } = metrics,
    { name: family, size: points } = book.style(0).font,
    out: Instruction[] = []
  const label = (text: string, x: number, y: number, width: number, height: number): void => {
    addAll(out, [
      { kind: 'path', path: rectangle(x, y, width, height), stroke: { colour: gridInk, width: 0.5 } },
      ...drawText(
        layoutText(
          [
            plainParagraph([{ text, font: { family, bold: false, italic: false }, size: points, colour: '#000000' }], {
              align: 'center',
            }),
          ],
          { frame: { x, y, width, height }, wrap: false, anchor: 'middle', centred: true },
          looks.fonts,
        ),
      ),
    ])
  }
  let x = size.width,
    y = size.height
  for (const span of across)
    for (const column of shownIn(columns, span)) {
      label(columnLetters(column), x, 0, columns.size(column), size.height)
      x += columns.size(column)
    }
  for (const span of down)
    for (const row of shownIn(rows, span)) {
      label(String(row), 0, y, size.width, rows.size(row))
      y += rows.size(row)
    }
  return out
}
