import { frozen, UserText, type ArtifactId, type Recorded, type Role, type StoredEdit } from '@office/core'
import { chartSigners, Margin, type PictureCutter } from '@office/draw'
import { z } from 'zod'
import { FormulaReads } from '../file/formula-reads.ts'
import { cleanBook } from '../file/clean-copy.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import type { Cell } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { cellName } from './places.ts'
import { seenWith } from './seen-with.ts'

export interface CopyOf { readonly role: Role; readonly from: ArtifactId; readonly cut?: PictureCutter | undefined; readonly title?: string | undefined }
export interface Guarded { readonly place: string; readonly what: string; readonly role: 'commenter' | 'editor'; readonly from: ArtifactId | undefined }
const changes = (role: Role): boolean => role === 'editor' || role === 'owner'
const withoutPaths = (text: string): string => text.replace(/'\[([^\][]+)\](?:[^']|'')*'!|\[([^[\]]+)\][^\s!'(),;+*/^&<>=[\]-]*!/g, (_all, quoted: string | undefined, bare: string | undefined) => `[${quoted ?? bare ?? ''}]Other!`)
const withoutPath = (cell: Cell): Cell => (cell.formula === undefined ? cell : { ...cell, formula: { ...cell.formula, parts: cell.formula.parts.map((p) => (typeof p === 'string' ? withoutPaths(p) : p)) } })

function shownTo(book: WorkbookReader, role: Role, cut: PictureCutter | undefined, title: string | undefined): WorkbookReader {
  const clean = cleanBook(book, true, cut), reads = new FormulaReads(book), { links, sources, comments } = book.margin
  const sheets = clean.sheets.map((sheet): SheetReader => {
    const source = book.sheet(sheet.id) ?? sheet, rows = new Map([...sheet.filledRows].map(([row, line]) => [row, [...line.values()].some((c) => c.formula !== undefined && reads.of(c.formula, source).outside) ? new Map([...line].map(([column, cell]) => [column, cell.formula !== undefined && reads.of(cell.formula, source).outside ? withoutPath(cell) : cell])) : line]))
    return { ...sheet, filledRows: rows, cellsIn: (row) => rows.get(row), cell: (row, column) => rows.get(row)?.get(column), used: sheet.used }
  })
  return {
    ...clean, title: UserText.parse(title ?? book.title), sheets, sheet: (id) => sheets.find((s) => s.id === id), margin: new Margin({ links, sources, comments: role === 'commenter' ? comments : [] }), outside: book.outside.map(({ number }) => ({ number, name: UserText.parse('Another workbook') })),
  }
}
export const snapshotFor = (book: WorkbookReader, role: Role, cut?: PictureCutter, title?: string): Uint8Array => saveSnapshot(changes(role) ? book : shownTo(book, role, cut, title))
export function copyOf(book: WorkbookReader, { role, from, cut, title }: CopyOf): Uint8Array {
  if (!changes(role)) return saveSnapshot(shownTo(book, 'viewer', cut, title))
  const { links, sources, comments } = book.margin
  return saveSnapshot(seenWith(book, { parts: ({ parts }) => ({ ...parts, notes: parts.notes.map((n) => ({ ...n, from: n.from ?? from })) }), margin: new Margin({ links, sources, comments: comments.map((c) => ({ ...c, from: c.from ?? from })) }) }))
}
export function guardedParts(book: WorkbookReader): readonly Guarded[] {
  const notes = book.sheets.flatMap((sheet) => sheet.parts.notes.map((n): Guarded => ({ place: cellName(sheet, sheet.rows.positionOf(n.row) ?? 1, sheet.columns.positionOf(n.column) ?? 1), what: 'note', role: 'editor', from: n.from })))
  return [...book.margin.comments.map((c): Guarded => ({ place: book.addressOf(c.at) ?? '', what: 'comment', role: 'commenter', from: c.from })), ...notes]
}

const onlyForEditors: ReadonlySet<string> = new Set(['setNote']), aboutComments: ReadonlySet<string> = new Set(['addComment', 'replyToComment', 'editComment', 'resolveComment', 'deleteComment', 'putMarginBack'])
const seenByAll: ReadonlySet<string> = new Set(['setCells', 'replaceText', 'setHyperlink', 'setConditionalFormats', 'setInputRule', 'setSensitivityTable', 'clearCells', 'copyCells', 'fillCells', 'setStyle', 'setSize', 'setHidden', 'setGroup', 'setReferences', 'mergeCells', 'insertRows', 'deleteRows', 'insertColumns', 'deleteColumns', 'insertCells', 'deleteCells', 'moveCells', 'setFilter', 'sort', 'addSheet', 'renameSheet', 'moveSheet', 'setSheetView', 'setCalculation', 'recalculate', 'goalSeek', 'rename'])
const namesOtherBook = /\[[^\]["]+\][^\]["]*!/
export function changeFor(recorded: Recorded, role: Role): Recorded | 'open it again' {
  if (changes(role)) return recorded
  const shown = recorded.edits.filter((e) => !onlyForEditors.has(e.edit) && !(role === 'viewer' && aboutComments.has(e.edit)))
  if (shown.some((e) => !seenByAll.has(e.edit) && !aboutComments.has(e.edit) || namesOtherBook.test(JSON.stringify(e.recorded)))) return 'open it again'
  return frozen({ ...recorded, edits: shown, undo: [], resultsBefore: undefined })
}
const By = z.looseObject({ by: z.string().regex(/^u_/) }), InSource = z.looseObject({ source: By }), Confirmed = z.looseObject({ links: z.array(z.looseObject({ confirmedBy: z.string().optional() })) })
export const signedBy = (edits: readonly StoredEdit[]): readonly string[] => edits.flatMap(({ recorded }) => {
  const own = By.safeParse(recorded), source = InSource.safeParse(recorded), links = Confirmed.safeParse(recorded)
  return [...(own.success ? [own.data.by] : []), ...(source.success ? [source.data.source.by] : []), ...(links.success ? links.data.links.flatMap((l) => l.confirmedBy ?? []) : []), ...chartSigners(recorded)]
})
