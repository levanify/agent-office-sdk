import { Schema } from 'effect'
import { UserText } from '@office/core'
import { attribute, element, flagAt, numberAt, textOf, withAttributes, type Element } from '@office/ooxml'
import { quotedSheet, readSpot, writeBox } from '../model/address.ts'
import type { Area } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { DefinedName, SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { PrintNames } from './page-setup.ts'
import { areaOf, boxIn } from './places.ts'
import { writtenFormula, type FormulaReader } from './read-formulas.ts'
import { readEscaped, writeEscaped } from './escaped-text.ts'
import { given } from './sheet-source.ts'
import { sliceOf, treeOf, type Slice } from './xml-slices.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

const printArea = '_xlnm.Print_Area',
  printTitles = '_xlnm.Print_Titles',
  filterArea = '_xlnm._FilterDatabase'
export interface FileNames {
  readonly names: readonly DefinedName[]
  readonly print: ReadonlyMap<SheetId, PrintNames>
}

function pieces(text: string): readonly string[] {
  const found: string[] = []
  let quoted = false,
    from = 0
  for (let i = 0; i < text.length; i++) {
    if (text[i] === "'") quoted = !quoted
    else if (text[i] === ',' && !quoted) {
      found.push(text.slice(from, i))
      from = i + 1
    }
  }
  return [...found, text.slice(from)]
}
function spots(
  text: string,
  sheet: SheetReader,
): readonly { readonly area: Area; readonly whole: string }[] | undefined {
  const read = pieces(text).map((p) => readSpot(p))
  return read.every((s) => s?.box !== undefined && s.sheet?.toLowerCase() === sheet.name.toLowerCase())
    ? read.flatMap((s) => (s?.box === undefined ? [] : [{ area: areaOf(s.box), whole: s.whole }]))
    : undefined
}
export function readNames(
  slices: readonly Slice[],
  sheets: readonly SheetReader[],
  first: SheetReader | undefined,
  formulas: FormulaReader,
): FileNames {
  const names: DefinedName[] = [],
    print = new Map<SheetId, PrintNames>(),
    seen = new Set<string>()
  const none: PrintNames = { areas: [], rows: undefined, columns: undefined }
  for (const e of slices.filter((s) => s.name === 'definedName').map(treeOf)) {
    const name = readEscaped(attribute(e, 'name') ?? ''),
      local = numberAt(e, 'localSheetId'),
      sheet = local === undefined ? undefined : sheets[local],
      text = textOf(e),
      key = keyOf(name, sheet?.id)
    if (name === '' || seen.has(key) || (local !== undefined && sheet === undefined)) continue
    seen.add(key)
    const own = sheet === undefined ? undefined : spots(text, sheet),
      before = sheet === undefined ? none : (print.get(sheet.id) ?? none)
    if (sheet !== undefined && name === filterArea) continue
    if (sheet !== undefined && own !== undefined && name === printArea) {
      print.set(sheet.id, { ...before, areas: own.map((s) => s.area) })
      continue
    }
    if (
      sheet !== undefined &&
      own !== undefined &&
      name === printTitles &&
      own.every((s) => s.whole === 'rows' || s.whole === 'columns')
    ) {
      print.set(sheet.id, {
        ...before,
        rows: own.find((s) => s.whole === 'rows')?.area,
        columns: own.find((s) => s.whole === 'columns')?.area,
      })
      continue
    }
    const on = sheet ?? first,
      means = on === undefined ? undefined : formulas.stored(text, on)
    if (means === undefined) continue
    const note = attribute(e, 'comment')
    names.push({
      name: readUserText(name),
      ...given('sheet', sheet?.id),
      means,
      hidden: flagAt(e, 'hidden') ?? false,
      ...given('note', note === undefined ? undefined : readUserText(readEscaped(note))),
    })
  }
  return { names, print }
}
const keyOf = (name: string, sheet: SheetId | undefined): string => `${name.toLowerCase()}|${sheet ?? ''}`

interface Wanted {
  readonly key: string
  readonly name: string
  readonly sheet: number | undefined
  readonly text: string
  readonly hidden: boolean
  readonly note: string | undefined
}
export function wantedNames(book: WorkbookReader): ReadonlyMap<string, Wanted> {
  const wanted = new Map<string, Wanted>(),
    numbers = new Map(book.sheets.map((s, i): readonly [SheetId, number] => [s.id, i])),
    [first] = book.sheets
  const want = (
    name: string,
    sheet: SheetId | undefined,
    text: string | undefined,
    hidden = false,
    note?: string,
  ): void => {
    const key = keyOf(name, sheet),
      number = sheet === undefined ? undefined : numbers.get(sheet)
    if (text !== undefined && text !== '' && (sheet === undefined || number !== undefined) && !wanted.has(key))
      wanted.set(key, { key, name, sheet: number, text, hidden, note })
  }
  for (const n of book.names) {
    const on = n.sheet === undefined ? first : (book.sheet(n.sheet) ?? first)
    if (on !== undefined) want(n.name, n.sheet, writtenFormula(n.means, { book, sheet: on }), n.hidden, n.note)
  }
  for (const sheet of book.sheets) {
    const { page, filter } = sheet.parts,
      prefix = `${quotedSheet(sheet.name)}!`
    const spot = (area: Area | undefined, whole: 'cells' | 'rows' | 'columns'): readonly string[] => {
      const box = area === undefined ? undefined : boxIn(sheet, area)
      return box === undefined ? [] : [prefix + fixed(writeBox(box, whole))]
    }
    want(printArea, sheet.id, page.printAreas.flatMap((a) => spot(a, 'cells')).join(','))
    want(printTitles, sheet.id, [...spot(page.repeatColumns, 'columns'), ...spot(page.repeatRows, 'rows')].join(','))
    want(filterArea, sheet.id, filter === null ? undefined : spot(filter.area, 'cells')[0], true)
  }
  return wanted
}
const fixed = (ref: string): string => ref.replace(/[A-Z]+|\d+/g, (part) => `$${part}`)
const same = (a: Wanted | undefined, b: Wanted): boolean =>
  a !== undefined &&
  a.name === b.name &&
  a.sheet === b.sheet &&
  a.text === b.text &&
  a.hidden === b.hidden &&
  a.note === b.note
export function writeNames(
  now: WorkbookReader,
  before: WorkbookReader,
  old: readonly Slice[],
): readonly Slice[] | undefined {
  const wanted = wantedNames(now),
    was = wantedNames(before),
    raw = new Map<string, Slice>()
  const sameSheets =
    now.sheets.length === before.sheets.length && now.sheets.every(({ id }, i) => before.sheets[i]?.id === id)
  if (sameSheets && wanted.size === was.size && [...wanted].every(([key, w]) => same(was.get(key), w))) return undefined
  for (const slice of old) {
    if (slice.name !== 'definedName') continue
    const e = treeOf(slice),
      local = numberAt(e, 'localSheetId'),
      key = keyOf(readEscaped(attribute(e, 'name') ?? ''), local === undefined ? undefined : before.sheets[local]?.id)
    if (!raw.has(key)) raw.set(key, slice)
  }
  return [...wanted.values()].map((w) => {
    const slice = raw.get(w.key)
    if (slice !== undefined && same(was.get(w.key), w)) return slice
    const base: Element = slice === undefined ? element('definedName') : treeOf(slice)
    return sliceOf({
      ...withAttributes(base, {
        name: writeEscaped(w.name),
        localSheetId: w.sheet,
        hidden: w.hidden ? true : undefined,
        comment: w.note === undefined ? undefined : writeEscaped(w.note),
      }),
      children: [w.text],
    })
  })
}
