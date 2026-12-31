import { Schema } from 'effect'
import { Amount, UserText, atOnce, listOf, record, type Steps } from '@office/core'
import { Margin, StoredMargin } from '@office/draw'
import { bytesOfText, OfficePackage, packFiles, textOfBytes, unpackFiles, type PackedFile } from '@office/ooxml'
import { Axis } from '../model/axis.ts'
import { columnKey, ColumnKey, rowKey, RowKey, SheetId } from '../model/ids.ts'
import { Workbook } from '../model/open-workbook.ts'
import { LineSize, SheetParts } from '../model/sheet-parts.ts'
import { CellStyle, StyleTable } from '../model/style.ts'
import {
  Calculation,
  Structure,
  DefinedName,
  OutsideBook,
  Sheet,
  Theme,
  visibilities,
  type SheetReader,
  type WorkbookReader,
} from '../model/workbook.ts'
import { sameBytes } from './changed-package.ts'
import { sameSize } from './column-sizes.ts'
import { NumberReader, NumberWriter } from './packed-numbers.ts'
import { packCells, Texts, unpackCells } from './packed-cells.ts'
import { OpenedFile } from './opened-file.ts'
import { keptParts, originalFile } from './read-workbook.ts'
import { upgraded } from './strict-files.ts'

const SizeRun = record({ first: Amount, count: Amount, size: LineSize })
const RowRun = record({ first: RowKey, count: RowKey, gone: Schema.optional(Schema.Literal(true)) })
const ColumnRun = record({ first: ColumnKey, count: ColumnKey, gone: Schema.optional(Schema.Literal(true)) })
const StoredSheet = record({
  id: SheetId,
  name: UserText,
  visibility: Schema.Literals(visibilities),
  part: Schema.optional(UserText),
  rows: listOf(RowRun),
  columns: listOf(ColumnRun),
  rowSizes: listOf(SizeRun),
  columnSizes: listOf(SizeRun),
  parts: SheetParts,
})
const StoredBook = record({
  format: Schema.Literal('agent-office-sheet'),
  version: Schema.Literal(1),
  title: UserText,
  sheets: listOf(StoredSheet),
  styles: listOf(CellStyle),
  names: listOf(DefinedName),
  structure: Schema.optional(Structure),
  calculation: Calculation,
  outside: listOf(OutsideBook),
  theme: Theme,
  unknownParts: listOf(UserText),
  changedHere: Schema.Boolean,
  originalDoubt: Schema.optional(UserText),
  margin: StoredMargin,
  keptPaths: listOf(UserText),
})
const readBook = Schema.decodeUnknownSync(Schema.fromJsonString(StoredBook))
type StoredBook = typeof StoredBook.Type
const StoredTexts = Schema.Array(Schema.String)
const readTexts = Schema.decodeUnknownSync(Schema.fromJsonString(StoredTexts))
const files = {
  book: 'book.json',
  cells: 'cells.bin',
  texts: 'texts.json',
  original: 'original.xlsx',
  kept: 'kept/',
} as const

function sizeRuns(sizes: ReadonlyMap<number, LineSize>): readonly unknown[] {
  const runs: { readonly first: number; readonly count: number; readonly size: LineSize }[] = []
  for (const [key, size] of [...sizes].sort(([a], [b]) => a - b)) {
    const last = runs.at(-1)
    if (last !== undefined && last.first + last.count === key && sameSize(last.size, size))
      runs[runs.length - 1] = { ...last, count: last.count + 1 }
    else runs.push({ first: key, count: 1, size })
  }
  return runs
}
const stored = (sheet: SheetReader): unknown => ({
  id: sheet.id,
  name: sheet.name,
  visibility: sheet.visibility,
  part: sheet.part,
  rows: sheet.rows.runs,
  columns: sheet.columns.runs,
  rowSizes: sizeRuns(sheet.rowSizes),
  columnSizes: sizeRuns(sheet.columnSizes),
  parts: sheet.parts,
})
const keptIn = (original: Uint8Array | undefined): ReadonlyMap<string, Uint8Array> =>
  original === undefined ? new Map() : keptParts(new OpenedFile(upgraded(OfficePackage.open(original))), original)

export function saveSnapshot(book: WorkbookReader): Uint8Array {
  const out = new NumberWriter(),
    texts = new Texts(),
    original = book.keptPart(originalFile),
    known = keptIn(original)
  for (const sheet of book.sheets) packCells(sheet, out, texts)
  const about = {
    format: 'agent-office-sheet',
    version: 1,
    title: book.title,
    sheets: book.sheets.map(stored),
    styles: book.styles,
    names: book.names,
    ...(book.structure === undefined ? {} : { structure: book.structure }),
    calculation: book.calculation,
    outside: book.outside,
    theme: book.theme,
    unknownParts: book.unknownParts,
    changedHere: book.changedHere,
    originalDoubt: book.originalDoubt,
    margin: { comments: book.margin.comments, links: book.margin.links, sources: book.margin.sources },
    keptPaths: book.keptPaths.filter((p) => p !== originalFile),
  }
  const squeezed = (path: string, bytes: Uint8Array): PackedFile => ({ path, bytes, squeeze: true }),
    changed = book.keptPaths.flatMap((path) => {
      const bytes = book.keptPart(path)
      return path === originalFile || bytes === undefined || sameBytes(bytes, known.get(path))
        ? []
        : [squeezed(files.kept + path, bytes)]
    })
  return packFiles([
    squeezed(files.book, bytesOfText(JSON.stringify(about))),
    squeezed(files.texts, bytesOfText(JSON.stringify(texts.all))),
    squeezed(files.cells, out.bytes()),
    ...(original === undefined ? [] : [{ path: files.original, bytes: original, squeeze: false }]),
    ...changed,
  ])
}

function bookIn(bytes: Uint8Array | undefined): StoredBook {
  if (bytes === undefined) throw new Error('This is not a snapshot of a workbook')
  return readBook(textOfBytes(bytes))
}
export const openSnapshot = (snapshot: Uint8Array): Workbook => atOnce(openingSnapshot(snapshot))
export function* openingSnapshot(snapshot: Uint8Array): Steps<Workbook> {
  const all = unpackFiles(snapshot),
    about = bookIn(all.get(files.book)),
    texts = readTexts(textOfBytes(all.get(files.texts) ?? bytesOfText('[]'))),
    from = new NumberReader(all.get(files.cells) ?? new Uint8Array())
  const ids = new Map<string, SheetId>(about.sheets.map((s) => [s.id, s.id])),
    sheetNamed = (text: string): SheetId => {
      const id = ids.get(text) ?? SheetId.make(text)
      ids.set(text, id)
      return id
    }
  yield
  const sheets: Sheet[] = []
  for (const s of about.sheets) {
    const sheet = new Sheet(
      s.id,
      s.name,
      s.parts,
      { rows: new Axis(rowKey, s.rows), columns: new Axis(columnKey, s.columns) },
      s.part,
    )
    if (s.visibility !== 'visible') sheet.show(s.visibility)
    for (const { first, count, size } of s.rowSizes)
      for (let i = 0; i < count; i++) sheet.putRowSize(rowKey(first + i), size)
    for (const { first, count, size } of s.columnSizes)
      for (let i = 0; i < count; i++) sheet.putColumnSize(columnKey(first + i), size)
    yield* unpackCells(sheet, from, texts, sheetNamed)
    sheets.push(sheet)
  }
  return new Workbook({
    title: about.title,
    sheets,
    styles: new StyleTable(about.styles),
    names: about.names,
    structure: about.structure,
    calculation: about.calculation,
    outside: about.outside,
    theme: about.theme,
    unknownParts: about.unknownParts,
    changedHere: about.changedHere,
    originalDoubt: about.originalDoubt,
    margin: new Margin(about.margin),
    kept: keptFrom(all, about.keptPaths),
  })
}
function keptFrom(all: ReadonlyMap<string, Uint8Array>, paths: readonly string[]): ReadonlyMap<string, Uint8Array> {
  const original = all.get(files.original),
    known = keptIn(original),
    kept = new Map<string, Uint8Array>()
  if (original !== undefined) kept.set(originalFile, original)
  for (const path of paths) {
    const bytes = all.get(files.kept + path) ?? known.get(path)
    if (bytes !== undefined) kept.set(path, bytes)
  }
  return kept
}
