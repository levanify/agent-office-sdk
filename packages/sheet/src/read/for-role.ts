import {
  giving,
  readAs,
  frozen,
  UserText,
  type ArtifactId,
  type PersonId,
  type Recorded,
  type Role,
  type StoredEdit,
} from '@office/core'
import { chartSigners, Margin, type PictureCutter } from '@office/draw'
import { Result, Schema } from 'effect'
import { loadFormula } from '../calculator/formula-text.ts'
import { FormulaReads } from '../file/formula-reads.ts'
import { cleanBook, foundIn } from '../file/clean-copy.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import type { Cell } from '../model/cell.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import { layoutIn } from '../model/meaning.ts'
import { plainStyle } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { cellName } from './places.ts'
import { seenWith } from './seen-with.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

export interface CopyOf {
  readonly role: Role
  readonly from: ArtifactId
  readonly cut?: PictureCutter | undefined
  readonly title?: string | undefined
}
export interface Guarded {
  readonly place: string
  readonly what: string
  readonly role: 'commenter' | 'editor'
  readonly from: ArtifactId | undefined
}
const changes = (role: Role): boolean => role === 'editor' || role === 'owner'
const withoutPaths = (text: string): string =>
  text.replace(
    /'\[([^\][]+)\](?:[^']|'')*'!|\[([^[\]]+)\][^\s!'(),;+*/^&<>=[\]-]*!/g,
    (_all, quoted: string | undefined, bare: string | undefined) => `[${quoted ?? bare ?? ''}]Other!`,
  )
const withoutPath = (cell: Cell): Cell =>
  cell.formula === undefined
    ? cell
    : {
        ...cell,
        formula: {
          ...cell.formula,
          parts: cell.formula.parts.map((p) => (typeof p === 'string' ? withoutPaths(p) : p)),
        },
      }

function shownTo(
  book: WorkbookReader,
  role: Role,
  cut: PictureCutter | undefined,
  title: string | undefined,
): WorkbookReader {
  const clean = cleanBook(book, true, cut),
    reads = new FormulaReads(book),
    { links, sources, comments } = book.margin
  const sheets = clean.sheets.map((sheet): SheetReader => {
    const source = book.sheet(sheet.id) ?? sheet,
      shown = (cell: Cell): Cell =>
        cell.formula !== undefined && reads.of(cell.formula, source).outside ? withoutPath(cell) : cell
    const lineOf = (line: ReadonlyMap<ColumnKey, Cell>): ReadonlyMap<ColumnKey, Cell> =>
        new Map([...line].map(([column, cell]) => [column, shown(cell)])),
      cellsIn = (row: RowKey): ReadonlyMap<ColumnKey, Cell> | undefined => {
        const line = sheet.cellsIn(row)
        return line === undefined ? undefined : lineOf(line)
      }
    let rows: ReadonlyMap<RowKey, ReadonlyMap<ColumnKey, Cell>> | undefined
    return {
      ...sheet,
      cellsIn,
      cell: (row, column) => {
        const cell = sheet.cell(row, column)
        return cell === undefined ? undefined : shown(cell)
      },
      get filledRows() {
        rows ??= new Map([...sheet.filledRows].map(([row, line]) => [row, lineOf(line)]))
        return rows
      },
    }
  })
  return {
    ...clean,
    title: readUserText(title ?? book.title),
    sheets,
    ...foundIn(sheets),
    margin: new Margin({ links, sources, comments: role === 'commenter' ? comments : [] }),
    outside: book.outside.map(({ number }) => ({ number, name: readUserText('') })),
  }
}
function leaving(book: WorkbookReader): WorkbookReader {
  const plain = plainStyle(),
    used = new Set<number>([
      0,
      ...book.sheets.flatMap((s) =>
        [...s.rowSizes.values(), ...s.columnSizes.values()].flatMap((size) => size.style ?? []),
      ),
    ])
  for (const sheet of book.sheets)
    for (const line of sheet.filledRows.values()) for (const cell of line.values()) used.add(cell.style)
  return { ...book, styles: book.styles.map((style, i) => (used.has(i) ? style : plain)) }
}
export const readerFor = (book: WorkbookReader, role: Role): WorkbookReader =>
  changes(role)
    ? book
    : {
        ...shownTo(book, role, undefined, undefined),
        calculator: book.calculator,
        layoutOf: (sheet) => layoutIn(book, book.sheet(sheet.id) ?? sheet),
      }
export function snapshotFor(
  book: WorkbookReader,
  role: Role,
  cut?: PictureCutter,
  title?: string,
  editingAs?: PersonId,
): Uint8Array {
  const visible = changes(role) ? book : leaving(shownTo(book, role, cut, title))
  if (role === 'owner' || !visible.sheets.some((s) => s.parts.rangePolicies !== undefined)) return saveSnapshot(visible)
  const own = seenWith(visible, {
    parts: ({ parts }) =>
      parts.rangePolicies === undefined
        ? parts
        : {
            ...parts,
            rangePolicies: parts.rangePolicies.map(({ area, grants }) => ({
              area,
              grants: role === 'editor' && editingAs !== undefined && grants.includes(editingAs) ? [editingAs] : [],
            })),
          },
  })
  return saveSnapshot({ ...own, structure: visible.structure })
}
export function copyOf(book: WorkbookReader, { role, from, cut, title }: CopyOf): Uint8Array {
  if (!changes(role)) return saveSnapshot(leaving(shownTo(book, 'viewer', cut, title)))
  const { links, sources, comments } = book.margin
  return saveSnapshot(
    seenWith(book, {
      parts: ({ parts }) => ({ ...parts, notes: parts.notes.map((n) => ({ ...n, from: n.from ?? from })) }),
      margin: new Margin({ links, sources, comments: comments.map((c) => ({ ...c, from: c.from ?? from })) }),
    }),
  )
}
export function guardedParts(book: WorkbookReader): readonly Guarded[] {
  const notes = book.sheets.flatMap((sheet) =>
    sheet.parts.notes.map((n): Guarded => ({
      place: cellName(sheet, sheet.rows.positionOf(n.row) ?? 1, sheet.columns.positionOf(n.column) ?? 1),
      what: 'note',
      role: 'editor',
      from: n.from,
    })),
  )
  return [
    ...book.margin.comments.map((c): Guarded => ({
      place: book.addressOf(c.at) ?? '',
      what: 'comment',
      role: 'commenter',
      from: c.from,
    })),
    ...notes,
  ]
}

const onlyForEditors: ReadonlySet<string> = new Set(['setNote']),
  aboutComments: ReadonlySet<string> = new Set([
    'addComment',
    'replyToComment',
    'editComment',
    'resolveComment',
    'deleteComment',
    'putMarginBack',
  ])
const seenByAll: ReadonlySet<string> = new Set([
  'setCells',
  'replaceText',
  'setHyperlink',
  'setConditionalFormats',
  'setInputRule',
  'setSensitivityTable',
  'clearCells',
  'copyCells',
  'fillCells',
  'setStyle',
  'setSize',
  'setHidden',
  'setGroup',
  'setReferences',
  'mergeCells',
  'insertRows',
  'deleteRows',
  'insertColumns',
  'deleteColumns',
  'insertCells',
  'deleteCells',
  'moveCells',
  'setFilter',
  'sort',
  'addSheet',
  'renameSheet',
  'moveSheet',
  'setSheetView',
  'setCalculation',
  'recalculate',
  'goalSeek',
  'rename',
])
const namesOtherBook = /\[[^\]["]+\][^\]["]*!/
const Marginal = giving({
  links: Schema.optional(Schema.Array(Schema.Unknown)),
  sources: Schema.optional(Schema.Array(Schema.Unknown)),
})
const bringsSourcesBack = ({ edit, recorded }: StoredEdit): boolean => {
  const its = edit === 'putMarginBack' ? readAs(Marginal, recorded) : undefined
  return its !== undefined && Result.isSuccess(its) && (its.success.links ?? its.success.sources) !== undefined
}
function namesUnseen(book: WorkbookReader, text: string): boolean {
  const said = new Set(text.toLowerCase().split(/[^\p{L}\p{N}_.]+/u)),
    reads = new FormulaReads(book),
    [first] = book.sheets
  return book.names.some(
    (n) =>
      said.has(n.name.toLowerCase()) &&
      (n.hidden || (first !== undefined && reads.of(loadFormula(n.means), first).outside)),
  )
}
export function changeFor(recorded: Recorded, role: Role, after: WorkbookReader): Recorded | 'open it again' {
  if (recorded.touched.some((touch) => 'writes' in touch && touch.writes.endsWith('/rangePolicies')))
    return 'open it again'
  if (changes(role)) return recorded
  if (
    (role === 'viewer' && recorded.edits.some(bringsSourcesBack)) ||
    namesUnseen(after, JSON.stringify(recorded.edits))
  )
    return 'open it again'
  const shown = recorded.edits.filter(
    (e) => !onlyForEditors.has(e.edit) && !(role === 'viewer' && aboutComments.has(e.edit)),
  )
  if (
    shown.some(
      (e) => (!seenByAll.has(e.edit) && !aboutComments.has(e.edit)) || namesOtherBook.test(JSON.stringify(e.recorded)),
    )
  )
    return 'open it again'
  return frozen({ ...recorded, edits: shown, undo: [], resultsBefore: undefined })
}
const By = giving({ by: Schema.String }),
  Signed = giving({ by: Schema.String, byName: Schema.String }),
  InSource = giving({ source: By }),
  Confirmed = giving({ links: Schema.Array(giving({ confirmedBy: Schema.optional(Schema.String) })) })
export const signedBy = (edits: readonly StoredEdit[]): readonly string[] =>
  edits.flatMap(({ recorded }) => {
    const own = readAs(Signed, recorded),
      source = readAs(InSource, recorded),
      links = readAs(Confirmed, recorded)
    return [
      ...(Result.isSuccess(own) ? [own.success.by] : []),
      ...(Result.isSuccess(source) ? [source.success.source.by] : []),
      ...(Result.isSuccess(links) ? links.success.links.flatMap((l) => l.confirmedBy ?? []) : []),
      ...chartSigners(recorded),
    ]
  })
