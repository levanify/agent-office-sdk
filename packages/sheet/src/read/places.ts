import { Schema } from 'effect'
import { refuse, UserText, type Place, type Refusal } from '@office/core'
import { columnLetters, quotedSheet, readSpot, writeBox } from '../model/address.ts'
import { areaIn, boxIn } from '../model/boxes.ts'
import type { SheetId } from '../model/ids.ts'
import { loadFormula, referencesIn } from '../calculator/formula-text.ts'
import { placeOfArea, readAreaName } from '../model/place.ts'
import { isHiddenDrawing, drawingsCalled } from '../model/drawing-place.ts'
import { tableBox } from '../model/table-area.ts'
import { filledBox, spotIn, type Spotted } from '../model/spotted.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

export { filledBox, spotIn, type Spotted } from '../model/spotted.ts'

export const cellName = (sheet: SheetReader, row: number, column: number): string =>
  `${quotedSheet(sheet.name)}!${columnLetters(column)}${row}`
export const boxName = ({ sheet, box, whole }: Spotted): string =>
  whole === 'sheet' ? quotedSheet(sheet.name) : `${quotedSheet(sheet.name)}!${writeBox(box, whole)}`
export function spotAt(book: WorkbookReader, address: string): Spotted | undefined {
  const byPlace = spotIn(book, address),
    alone = book.sheetNamed(address) ?? book.sheets.find((s) => s.id === address)
  if (byPlace !== undefined) return byPlace
  if (alone !== undefined) return { sheet: alone, box: filledBox(alone), whole: 'sheet' }
  const spot = readSpot(address),
    [only, ...more] = book.sheets,
    sheet = spot?.sheet === undefined ? (more.length === 0 ? only : undefined) : book.sheetNamed(spot.sheet)
  if (spot !== undefined && sheet !== undefined)
    return spot.box === undefined
      ? { sheet, box: filledBox(sheet), whole: 'sheet' }
      : { sheet, box: spot.box, whole: spot.whole }
  return tableOrName(book, address)
}
function tableOrName(book: WorkbookReader, said: string): Spotted | undefined {
  const wanted = said.toLowerCase()
  for (const sheet of book.sheets)
    for (const table of sheet.parts.tables)
      if (table.name.toLowerCase() === wanted || table.id === said) {
        const box = tableBox(sheet, table)?.box
        return box === undefined ? undefined : { sheet, box, whole: 'cells' }
      }
  const name = book.names.find((n) => n.name.toLowerCase() === wanted),
    formula = name === undefined ? undefined : loadFormula(name.means),
    [reference] = formula === undefined ? [] : referencesIn(formula),
    sheet = reference?.sheet === undefined ? undefined : book.sheet(reference.sheet)
  const box =
    reference === undefined || sheet === undefined || formula?.parts.length !== 1
      ? undefined
      : boxIn(sheet, reference.area)
  return sheet === undefined || box === undefined || reference === undefined
    ? undefined
    : { sheet, box, whole: reference.shape === 'rows' || reference.shape === 'columns' ? reference.shape : 'cells' }
}
export function placeOfSpot({ sheet, box, whole }: Spotted): Place | undefined {
  const area = areaIn(sheet, box)
  return area === undefined ? undefined : placeOfArea(sheet.id, area, whole)
}
export function placeAt(book: WorkbookReader, address: string): Place | undefined {
  const spot = spotAt(book, address)
  return spot === undefined ? undefined : placeOfSpot(spot)
}
export function shownAt(book: WorkbookReader, place: Place): string | undefined {
  const direct = book.addressOf(Schema.decodeUnknownSync(UserText)(place))
  if (direct !== undefined) return direct
  const [first = '', ...rest] = place.split('/')
  if (first.startsWith('w_')) {
    const numbers = /^(w_[^/]+\/[^/]+\/[^/]+)\/(?:numbers|edges)$/.exec(place)?.[1]
    if (numbers !== undefined) return book.addressOf(Schema.decodeUnknownSync(UserText)(numbers))
    const note = /^(w_[^/]+\/[^/]+\/[^/]+)\/note$/.exec(place)?.[1],
      at = note === undefined ? undefined : book.addressOf(Schema.decodeUnknownSync(UserText)(note)),
      sheet = book.sheets.find((s) => s.id === first)
    return at !== undefined
      ? `the note at ${at}`
      : sheet === undefined || readAreaName(place) !== undefined
        ? undefined
        : `the ${rest[0] ?? 'settings'} of ${quotedSheet(sheet.name)}`
  }
  if (first === 'structure') return 'the workbook structure'
  if (first === 'sheets' || first === 'tabs') return 'the order of the sheets'
  if (first === 'outside') return 'the links to other workbooks'
  if (first === 'names') return `the name ${rest.join('/')}`
  if (first === 'sheetnames') return `the sheet name ${rest.join('/')}`
  if (first.startsWith('g_')) return book.addressOf(Schema.decodeUnknownSync(UserText)(first))
  const comment = book.margin.comments.find((c) => place.endsWith(c.id))?.at,
    link = book.margin.links.find((l) => place.endsWith(l.id))?.at,
    source = book.margin.sources.find((s) => place.endsWith(s.id))?.at,
    at = comment ?? link ?? source
  return at !== undefined
    ? book.addressOf(at)
    : first === 'calculation'
      ? 'the calculation settings'
      : first === 'title'
        ? 'the title'
        : undefined
}
export function sheetAt(book: WorkbookReader, place: string | undefined): SheetId | Refusal {
  const visible = book.sheets.filter((s) => s.visibility === 'visible'),
    [first] = visible.length > 0 ? visible : book.sheets,
    spot = place === undefined ? undefined : spotAt(book, place)
  if (place !== undefined)
    return spot === undefined
      ? notThere(book, place)
      : spot.whole === 'sheet'
        ? spot.sheet.id
        : refuse(
            'invalid',
            `A delimited file holds one whole sheet. Name only the sheet, such as ${quotedSheet(spot.sheet.name)}`,
          )
  return first === undefined ? notThere(book, 'the first sheet') : first.id
}
export function notThere(book: WorkbookReader, address: string): Refusal {
  const [drawn, another] = drawingsCalled(book, address).filter(({ drawing }) => !isHiddenDrawing(drawing))
  if (drawn !== undefined && another === undefined)
    return refuse(
      'invalid',
      `"${address}" is a ${drawn.drawing.kind === 'kept' ? 'drawing' : drawn.drawing.kind}, and holds no cells. Ask for the outline of this place, which says what it shows`,
    )
  return refuse(
    'invalid',
    `There is nothing at "${address}". Name cells such as ${quotedSheet(book.sheets[0]?.name ?? 'Sheet1')}!A1:D20, a sheet, a table or a name. The sheets are: ${book.sheets
      .slice(0, 20)
      .map((s) => s.name)
      .join(', ')}`,
  )
}
