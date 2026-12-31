import { Schema } from 'effect'
import { isHiddenDrawing } from '../model/drawing-place.ts'
import { KeptXml, UserText } from '@office/core'
import { Margin, mayOpen, nameForAll, ShownPictures, type PictureCutter } from '@office/draw'
import {
  attribute,
  child,
  element,
  elementsOf,
  everyElement,
  mapElements,
  readXml,
  textOf,
  textOfBytes,
  withAttributes,
  withChildren,
  writeXml,
  type Element,
  type Node,
} from '@office/ooxml'
import { pictureIn, type Cell, type StoredFormula } from '../model/cell.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import { chartHeld, chartNow, withoutHiddenNames } from '../calculator/chart-cells.ts'
import { loadFormula } from '../calculator/formula-text.ts'
import { tokensIn, Unreadable } from '../calculator/formula-tokens.ts'
import { FormatRule, InputRule, Table, type Drawing, type SheetParts } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { FormulaReads } from './formula-reads.ts'

const chartParts: ReadonlySet<string> = new Set([
  'mc:AlternateContent',
  'c:date1904',
  'c:lang',
  'c:roundedCorners',
  'c:style',
  'c:clrMapOvr',
  'c:chart',
  'c:spPr',
  'c:txPr',
  'cx:chartData',
  'cx:chart',
  'cx:spPr',
  'cx:txPr',
])
const notShown: ReadonlySet<string> = new Set([
  'a:extLst',
  'a:blipFill',
  'c:pivotSource',
  'c:pivotFmts',
  'cx:externalData',
  'cx:extLst',
  'a:hlinkClick',
  'a:hlinkHover',
])
const pathLike = /^[^\\/]*[\\/].*\.\w{2,5}$|^[A-Za-z]:\\|^\\\\/
const keptOf = (e: Element): KeptXml => Schema.decodeUnknownSync(KeptXml)(writeXml(e, false))
const shownExtras: ReadonlySet<string> = new Set([
  'c15:datalabelsRange',
  'c15:showDataLabelsRange',
  'c16r3:dataDisplayOptions16',
])
function shownExtensions(list: Element): readonly Node[] {
  const kept = elementsOf(list).flatMap((e) => {
    const inside = elementsOf(e).filter((c) => shownExtras.has(c.name) && !textOf(child(c, 'c15:f')).includes('['))
    return inside.length === 0 ? [] : [withChildren(e, inside)]
  })
  return kept.length === 0 ? [] : [withChildren(list, kept)]
}
const withoutHidden = (e: Element): Element =>
  withChildren(
    e,
    e.children.flatMap((c): readonly Node[] =>
      typeof c === 'string'
        ? [c]
        : c.name === 'c:extLst'
          ? shownExtensions(c)
          : notShown.has(c.name)
            ? []
            : [withoutHidden(c)],
    ),
  )

export function cleanChart(tree: Element): Element {
  const shown = withoutHidden(
    withChildren(
      tree,
      elementsOf(tree).filter(
        (c) => chartParts.has(c.name) && (c.name !== 'mc:AlternateContent' || writeXml(c, false).includes('c14:style')),
      ),
    ),
  )
  return mapElements(shown, (e) => {
    if (e.name === 'c:tx') {
      const ref = child(e, 'c:strRef')
      return ref !== undefined && outsideText(textOf(child(ref, 'c:f')))
        ? element('c:tx', {}, [element('c:v', {}, [textOf(child(child(child(ref, 'c:strCache'), 'c:pt'), 'c:v'))])])
        : e
    }
    if (e.name.startsWith('cx:') && outsideText(textOf(child(e, 'cx:f'))))
      return withChildren(
        e,
        elementsOf(e).filter((c) => c.name !== 'cx:f'),
      )
    const next = elementsOf(e).map((c) =>
      (c.name === 'c:numRef' || c.name === 'c:strRef') && outsideText(textOf(child(c, 'c:f'))) ? asTyped(c) : c,
    )
    return next.some((c, i) => c !== elementsOf(e)[i]) ? withChildren(e, next) : e
  })
}
const outsideText = (formula: string): boolean => formula.includes('[')
const asTyped = (ref: Element): Element => {
  const numbers = ref.name === 'c:numRef',
    cache = child(ref, numbers ? 'c:numCache' : 'c:strCache')
  return withChildren(
    element(numbers ? 'c:numLit' : 'c:strLit'),
    cache === undefined ? [element('c:ptCount', { val: 0 })] : elementsOf(cache),
  )
}

interface CleanPicture {
  readonly part: UserText
  readonly kept?: KeptXml
}
function cleanPicture(
  kept: KeptXml | undefined,
  bytes: Uint8Array,
  read: (path: string) => Uint8Array | undefined,
  pictures: ShownPictures,
): CleanPicture {
  const used: string[] = [],
    tree =
      kept === undefined
        ? undefined
        : pictures.shown(
            withoutHidden(readXml(kept)),
            (value) => read(value.slice(value.indexOf(':') + 1)),
            (path) => {
              used.push(path)
              return `image:${path}`
            },
          ),
    [part] = used
  if (tree === undefined || part === undefined || used.length > 1)
    return { part: Schema.decodeUnknownSync(UserText)(pictures.of(bytes).path) }
  const isPlain = [...everyElement(tree)].every(
    (e) =>
      (attribute(e, 'macro') ?? '') === '' &&
      !e.name.startsWith('mc:') &&
      Object.entries(e.attributes).every(([name, value]) => !name.startsWith('r:') || value === `image:${part}`),
  )
  return { part: Schema.decodeUnknownSync(UserText)(part), ...(isPlain ? { kept: keptOf(tree) } : {}) }
}
function cleanDrawing(drawing: Drawing, book: WorkbookReader, pictures: ShownPictures): readonly Drawing[] {
  const { kept: _kept, chart: _chart, overlay: _overlay, part: _part, about, ...own } = drawing,
    rest = { ...own, name: Schema.decodeUnknownSync(UserText)(nameForAll(own.name)) },
    said = about === undefined || pathLike.test(about) || nameForAll(about) !== about ? {} : { about },
    bytes = drawing.part === undefined ? undefined : book.keptPart(drawing.part)
  if (drawing.kind === 'chart') {
    const now = drawing.chart === undefined ? undefined : chartNow(book, drawing),
      text =
        now === undefined
          ? (drawing.chart ?? (bytes === undefined ? undefined : textOfBytes(bytes)))
          : chartHeld(now.files).chart
    return text === undefined
      ? []
      : [{ ...rest, ...said, chart: keptOf(cleanChart(readXml(withoutHiddenNames(text, book)))) }]
  }
  if (drawing.kind === 'picture')
    return bytes === undefined
      ? []
      : [{ ...rest, ...said, ...cleanPicture(drawing.kept, bytes, book.keptPart, pictures) }]
  const tree = drawing.kept === undefined ? undefined : withoutHidden(readXml(drawing.kept))
  if (tree === undefined || tree.name === 'mc:AlternateContent') return []
  for (const e of everyElement(tree))
    if (
      Object.keys(e.attributes).some((a) => a.startsWith('r:')) ||
      (attribute(e, 'macro') ?? '') !== '' ||
      (attribute(e, 'textlink') ?? '') !== '' ||
      e.name.startsWith('mc:')
    )
      return []
  return [
    {
      ...rest,
      ...said,
      kept: keptOf(
        mapElements(tree, (e) =>
          e.name === 'xdr:cNvPr'
            ? withAttributes(e, { name: nameForAll(attribute(e, 'name') ?? ''), descr: undefined, title: undefined })
            : e,
        ),
      ),
    },
  ]
}

function cleanParts(
  sheet: SheetReader,
  book: WorkbookReader,
  reads: FormulaReads,
  formulas: boolean,
  pictures: ShownPictures,
): SheetParts {
  const { parts } = sheet,
    outside = (f: StoredFormula | undefined): boolean => f !== undefined && reads.of(loadFormula(f), sheet).outside
  const tables = parts.tables.map((t) =>
    Schema.decodeUnknownSync(Table)({
      ...t,
      part: undefined,
      filter: t.filter === undefined ? undefined : { ...t.filter, kept: undefined },
      columns: t.columns.map((c) => ({
        ...c,
        formula: formulas && !outside(c.formula) ? c.formula : undefined,
        totalFormula: formulas && !outside(c.totalFormula) ? c.totalFormula : undefined,
      })),
    }),
  )
  return {
    ...parts,
    scenarios: undefined,
    foreignScenarios: undefined,
    notes: [],
    tables,
    filter: parts.filter === null ? null : { area: parts.filter.area, columns: parts.filter.columns },
    protection: parts.protection === null ? null : { allowed: parts.protection.allowed },
    links: parts.links.filter((l) => l.inside || mayOpen(l.to)),
    drawings: parts.drawings.filter((d) => !isHiddenDrawing(d)).flatMap((d) => cleanDrawing(d, book, pictures)),
    sparklines: parts.sparklines.filter((s) => !outside(s.source)),
    inputRules: parts.inputRules
      .filter((r) => !outside(r.first) && !outside(r.second))
      .map((r) => Schema.decodeUnknownSync(InputRule)(r)),
    formatRules: parts.formatRules
      .filter((r) => !r.formulas.some(outside) && !r.stops.some((s) => outside(s.value)))
      .map((r) => Schema.decodeUnknownSync(FormatRule)({ ...r, kept: undefined })),
  }
}
function namesSaid(book: WorkbookReader, formulas: boolean): ReadonlySet<string> {
  const said = new Set<string>(),
    read = new Set<string>()
  const add = (parts: readonly unknown[]): void => {
    for (const part of parts) {
      if (typeof part !== 'string' || read.has(part)) continue
      read.add(part)
      for (const word of wordsIn(part)) said.add(word)
    }
  }
  const stored = (f: StoredFormula | undefined): void => {
    if (f !== undefined) add(loadFormula(f).parts)
  }
  for (const sheet of book.sheets) {
    if (formulas)
      for (const cells of sheet.filledRows.values())
        for (const cell of cells.values()) if (cell.formula !== undefined) add(cell.formula.parts)
    for (const rule of sheet.parts.formatRules) {
      rule.formulas.forEach(stored)
      for (const s of rule.stops) stored(s.value)
    }
    for (const rule of sheet.parts.inputRules) {
      stored(rule.first)
      stored(rule.second)
    }
  }
  for (let size = -1; size !== said.size;) {
    size = said.size
    for (const n of book.names) if (said.has(n.name.toLowerCase())) stored(n.means)
  }
  return said
}
function wordsIn(text: string): readonly string[] {
  try {
    return tokensIn(text).flatMap((t) => (t.kind === 'word' ? [t.text.toLowerCase()] : []))
  } catch (problem) {
    if (problem instanceof Unreadable) return text.toLowerCase().split(/[^\w.\u0080-\uffff\\]+/)
    throw problem
  }
}

export const foundIn = (sheets: readonly SheetReader[]): Pick<WorkbookReader, 'sheet' | 'sheetNamed'> => ({
  sheet: (id) => sheets.find((s) => s.id === id),
  sheetNamed: (name) => {
    const wanted = name.toLowerCase()
    return sheets.find((s) => s.name.toLowerCase() === wanted)
  },
})
function withCleanPictures(
  { cell, cellsIn, filledRows }: SheetReader,
  book: WorkbookReader,
  pictures: ShownPictures,
): Pick<SheetReader, 'cell' | 'cellsIn' | 'filledRows'> {
  const cleaned = new Map<RowKey, ReadonlyMap<ColumnKey, Cell>>()
  for (const [row, cells] of filledRows)
    if ([...cells.values()].some((one) => pictureIn(one) !== undefined))
      cleaned.set(
        row,
        new Map(
          [...cells].map(([column, one]) => {
            const picture = pictureIn(one),
              bytes = picture === undefined ? undefined : book.keptPart(picture.part)
            if (picture === undefined) return [column, one]
            const { about } = picture
            return [
              column,
              {
                ...one,
                typed:
                  bytes === undefined
                    ? { error: '#VALUE!' }
                    : {
                        error: '#VALUE!',
                        picture: {
                          part: Schema.decodeUnknownSync(UserText)(pictures.of(bytes).path),
                          about:
                            pathLike.test(about) || nameForAll(about) !== about
                              ? Schema.decodeUnknownSync(UserText)('')
                              : about,
                        },
                      },
              },
            ]
          }),
        ),
      )
  if (cleaned.size === 0) return { cell, cellsIn, filledRows }
  return {
    cell: (row, column) => (cleaned.get(row) ?? cellsIn(row))?.get(column),
    cellsIn: (row) => cleaned.get(row) ?? cellsIn(row),
    filledRows: new Map([...filledRows].map(([row, cells]) => [row, cleaned.get(row) ?? cells])),
  }
}
export function cleanBook(book: WorkbookReader, formulas: boolean, cut?: PictureCutter): WorkbookReader {
  const pictures = new ShownPictures('xl/media', cut),
    reads = new FormulaReads(book),
    said = namesSaid(book, formulas)
  const sheets = book.sheets.map((sheet): SheetReader => ({
    id: sheet.id,
    name: sheet.name,
    visibility: sheet.visibility,
    rows: sheet.rows,
    columns: sheet.columns,
    rowSizes: sheet.rowSizes,
    columnSizes: sheet.columnSizes,
    parts: cleanParts(sheet, book, reads, formulas, pictures),
    part: undefined,
    ...withCleanPictures(sheet, book, pictures),
    used: sheet.used,
  }))
  const names = book.names
    .filter(
      (n) =>
        (said.has(n.name.toLowerCase()) || (formulas && !n.hidden)) &&
        !reads.of(loadFormula(n.means), sheets.find((s) => s.id === n.sheet) ?? sheets[0] ?? emptySheet(book)).outside,
    )
    .map(({ name, sheet, means, hidden }) =>
      sheet === undefined ? { name, means, hidden } : { name, sheet, means, hidden },
    )
  return {
    kind: 'sheet',
    title: book.title,
    sheets,
    ...foundIn(sheets),
    styles: book.styles,
    style: book.style,
    names,
    calculation: book.calculation,
    outside: [],
    theme: book.theme,
    unknownParts: [],
    keptPart: (path) => pictures.made.get(path)?.bytes,
    keptPaths: [...pictures.made.keys()],
    changedHere: true,
    originalDoubt: book.originalDoubt,
    seen: book.seen,
    overlaps: book.overlaps,
    margin: new Margin(),
    calculator: undefined,
    anchorFor: book.anchorFor,
    addressOf: book.addressOf,
  }
}
function emptySheet(book: WorkbookReader): SheetReader {
  const [first] = book.sheets
  if (first === undefined) throw new Error('A workbook has at least one sheet')
  return first
}
