import { watchSpots } from '../model/watched.ts'
import { registrationOf, portableFunction, type PortableFunction } from './named-functions.ts'
import type { Refusal } from '@office/core'
import type { SessionRead } from '@office/draw'
import { recordedEntry } from './recorded-display.ts'
import { textInShape } from '../model/shape-text.ts'
import { quotedSheet } from '../model/address.ts'
import { shownValue } from '../model/cell.ts'
import { drawingsCalled, type DrawingPlace } from '../model/drawing-place.ts'
import { headingsAbove, layoutIn } from '../model/meaning.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { cornerUnder } from '../model/sheet-grid.ts'
import { scenariosOn } from '../model/scenario-status.ts'
import { pivotsOn } from '../model/pivot-status.ts'
import { writeFormula, loadFormula } from '../calculator/formula-text.ts'
import { chartWords } from './chart-words.ts'
import { checksOf } from './checks.ts'
import { boxName, cellName, notThere, spotAt } from './places.ts'

export interface OutlineEntry {
  readonly place: string
  readonly title: string
  readonly id?: string
  readonly registeredFunction?: NonNullable<ReturnType<typeof registrationOf>>
  readonly namedFunction?: PortableFunction
}
export interface OutlineAsk extends Pick<SessionRead, 'historyDisplay'> {
  readonly place: string | undefined
  readonly after: string | undefined
  readonly limit: number
}
const shorter = (text: string, most = 200): string => (text.length > most ? `${text.slice(0, most)}...` : text)

export function outlineOf(
  book: WorkbookReader,
  { place, after, limit, historyDisplay }: OutlineAsk,
): { readonly outline: readonly OutlineEntry[]; readonly next?: string } | Refusal {
  const original = historyDisplay !== undefined,
    spot = place === undefined ? undefined : spotAt(book, place),
    [drawn, other] = place === undefined || spot !== undefined ? [] : drawingsCalled(book, place)
  if (drawn !== undefined && other === undefined)
    return {
      outline: [
        {
          ...ofDrawing(book, drawn, original),
          ...(drawn.drawing.kind === 'chart' ? { title: chartWords(book, drawn.drawing, true, original) } : {}),
        },
      ],
    }
  if (place !== undefined && spot === undefined) return notThere(book, place)
  const all =
    spot === undefined
      ? [...book.sheets.flatMap((sheet) => ofSheet(book, sheet, original)), ...namesOf(book)]
      : [
          ...ofSheet(book, spot.sheet, original),
          ...checksOf(book, spot.sheet.id).map((c) => ({
            place: c.place,
            title: `${c.says}${c.value === undefined ? '' : ` (${c.value})`}`,
          })),
        ]
  const from = after === undefined ? 0 : Number(after),
    end = from + limit,
    page = all.slice(from, end)
  return { outline: original ? page.map(recordedEntry) : page, ...(end < all.length ? { next: String(end) } : {}) }
}
function ofSheet(book: WorkbookReader, sheet: SheetReader, original: boolean): readonly OutlineEntry[] {
  const { rows, columns } = sheet.used,
    layout = layoutIn(book, sheet),
    { parts } = sheet,
    hidden = sheet.visibility === 'visible' ? '' : ', hidden',
    frozen = parts.protection === null ? '' : ', protected'
  const whole = {
    place: quotedSheet(sheet.name),
    id: sheet.id,
    title:
      parts.chartTab === true
        ? `Chart tab${hidden}`
        : rows === 0
          ? `An empty sheet${hidden}`
          : `Sheet with ${rows} rows and ${columns} columns${hidden}${frozen}`,
  }
  const blocks = layout.blocks
    .filter((b) => !tableBoxes(sheet).some((t) => t.box.fromRow <= b.top && t.box.toRow >= b.bottom))
    .slice(0, 200)
    .map((block): OutlineEntry => {
      const label = layout.labels.filter((l) => l < block.top).at(-1),
        headings = Array.from({ length: Math.min(columns, 40) }, (_, i) =>
          headingsAbove(sheet, layout, block.headings + 1, i + 1).join(' '),
        ).filter((t) => t !== '')
      const above =
        label === undefined || layout.blocks.some((b) => b.top > label && b.bottom < block.top)
          ? ''
          : firstText(sheet, label)
      return {
        place: boxName({
          sheet,
          whole: 'cells',
          box: { fromRow: block.top, toRow: block.bottom, fromColumn: 1, toColumn: Math.max(1, columns) },
        }),
        title:
          above === '' && headings.length === 0
            ? 'Cells without headings'
            : shorter([above, headings.join(', ')].filter((t) => t !== '').join(': ')),
      }
    })
  const tables = tableBoxes(sheet).map(({ table, box }): OutlineEntry => ({
    place: boxName({ sheet, box, whole: 'cells' }),
    id: table.id,
    title: shorter(`Table ${table.name}: ${table.columns.map((c) => c.name).join(', ')}`),
  }))
  const drawings = parts.drawings.map((drawing) => ofDrawing(book, { sheet, drawing }, original))
  const pivots = pivotsOn(book, sheet).map(
    ({
      at,
      state,
      source,
      rows,
      columns,
      aggregate,
      values,
      rowDates,
      columnDates,
      rowOrder,
      chart,
      expression,
      filtersFrom,
      filter,
      showAs,
      dateWindow,
    }) => ({
      place: at,
      title: shorter(
        `Pivot · ${state} · ${source ?? 'Missing source'}${filtersFrom === undefined ? '' : ' · filters from ' + filtersFrom}${chart === undefined ? '' : ' · chart ' + chart}${expression === undefined ? '' : ' · ' + expression.name + ' (' + expression.scope + ') ' + expression.formula}${showAs === undefined ? '' : ' · ' + showAs}${dateWindow === undefined ? '' : ' · ' + dateWindow.field + ' ' + dateWindow.from + ' to ' + dateWindow.through + (dateWindow.granularity === undefined ? '' : ' (' + dateWindow.granularity + ')')}${filter === undefined ? '' : ' · ' + filter.field + ' in ' + JSON.stringify(filter.members)} · ${aggregate} of ${values ?? '?'} by ${rows ?? '?'} and ${columns ?? '?'}${rowDates === undefined ? '' : ' · rows by ' + rowDates}${columnDates === undefined ? '' : ' · columns by ' + columnDates}${rowOrder === undefined ? '' : ' · ' + rowOrder + ' first'}`,
      ),
    }),
  )
  const cases = scenariosOn(sheet).flatMap((scenario) =>
    scenario.inputs.map(({ at, saved, current, state }) => ({
      place: at ?? quotedSheet(sheet.name),
      title: shorter(
        `Scenario · ${scenario.name} · ${state} · saved ${JSON.stringify(saved)} · now ${JSON.stringify(current ?? null)}`,
      ),
    })),
  )
  const watches = watchSpots(sheet).map(({ row, column }) => ({
    place: cellName(sheet, row, column),
    title: 'Watched cell',
  }))
  return [whole, ...blocks, ...tables, ...pivots, ...cases, ...drawings, ...watches]
}
function ofDrawing(book: WorkbookReader, { sheet, drawing }: DrawingPlace, original: boolean): OutlineEntry {
  const from = cornerUnder(book, sheet, drawing),
    row = sheet.rows.positionOf(from.row) ?? 1,
    column = sheet.columns.positionOf(from.column) ?? 1
  const text = original ? undefined : textInShape(drawing)
  return {
    place: cellName(sheet, row, column),
    id: drawing.id,
    title:
      drawing.kind === 'chart'
        ? chartWords(book, drawing, false)
        : `${drawing.kind === 'picture' ? 'Picture' : 'Drawing'} ${drawing.name}${text === undefined || text === '' ? '' : ' · ' + shorter(text)}`,
  }
}
function firstText(sheet: SheetReader, row: number): string {
  const key = sheet.rows.keyAt(row)
  for (const cell of (key === undefined ? undefined : sheet.cellsIn(key))?.values() ?? []) {
    const value = shownValue(cell)
    if (typeof value === 'string') return value
  }
  return ''
}
function namesOf(book: WorkbookReader): readonly OutlineEntry[] {
  return book.names
    .filter((n) => !n.hidden)
    .flatMap((n) => {
      const sheet = n.sheet === undefined ? book.sheets[0] : book.sheet(n.sheet)
      if (sheet === undefined) return []
      const registeredFunction = registrationOf(n)
      const namedFunction = portableFunction(book, n)
      const title =
        namedFunction === null
          ? 'Workbook-specific function'
          : shorter(
              `Name${n.sheet === undefined ? '' : ' in ' + sheet.name}: ${writeFormula(loadFormula(n.means), { book, sheet })}`,
            )
      return [
        {
          place: n.name,
          title,
          ...(registeredFunction ? { registeredFunction } : {}),
          ...(namedFunction ? { namedFunction } : {}),
        },
      ]
    })
}
