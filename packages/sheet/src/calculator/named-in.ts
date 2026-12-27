import type { SheetId } from '../model/ids.ts'
import type { DefinedName, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { boundSheet, type SheetWords } from './formula-tokens.ts'

export interface NamingSheet extends Pick<SheetReader, 'id' | 'name'> {
  readonly parts: Pick<SheetReader['parts'], 'tables'>
}
export interface Naming extends Pick<WorkbookReader, 'names' | 'sheetsBefore'> {
  readonly sheets: readonly NamingSheet[]
}
export interface SaidName {
  readonly name: string
  readonly sheet: SheetWords | undefined
}
export type Look = (lower: string, sheet: SheetId | undefined) => DefinedName | undefined
const called = <S extends Pick<NamingSheet, 'name'>>(sheets: readonly S[], name: string): S | undefined =>
  sheets.find((s) => s.name === name) ?? sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())
export function sheetMeant<S extends NamingSheet>(
  { sheets, sheetsBefore = [] }: { readonly sheets: readonly S[]; readonly sheetsBefore?: Naming['sheetsBefore'] },
  name: string,
): S | undefined {
  const bound = boundSheet(name),
    now = bound === undefined ? called(sheets, name) : undefined,
    id = bound ?? called(sheetsBefore, name)?.id
  return now ?? sheets.find((s) => s.id === id)
}
const oneByOne =
  (names: readonly DefinedName[]): Look =>
  (lower, sheet) =>
    names.find((n) => n.sheet === sheet && n.name.toLowerCase() === lower)
export function namedIn(
  book: Naming,
  { name, sheet }: SaidName,
  home: SheetId,
  look: Look = oneByOne(book.names),
): DefinedName | 'no such sheet' | undefined {
  if (sheet?.book !== undefined) return undefined
  const on = sheet === undefined ? home : sheetMeant(book, sheet.first)?.id,
    lower = name.toLowerCase()
  return on === undefined ? 'no such sheet' : (look(lower, on) ?? look(lower, undefined))
}
export const versionedFunction = (name: string): boolean =>
  /^AO_[A-Z][A-Z0-9]{0,23}_[A-Z][A-Z0-9]{0,23}_V[1-9][0-9]{0,5}$/i.test(name)
export const standsInForGoogle = (name: string): boolean => name.toLowerCase() === '__xludf.dummyfunction'
