import { isRefusal, UserText } from '@office/core'
import { childrenOf, element, type Element } from '@office/ooxml'
import { loadFormula, readFormula, storeFormula, writeFormula, type Where } from '../calculator/formula-text.ts'
import { tokensIn, Unreadable, type Token } from '../calculator/formula-tokens.ts'
import { quotedSheet } from '../model/address.ts'
import type { ErrorCode, Formula } from '../model/cell.ts'
import { whyBadName } from '../model/defined-name.ts'
import type { DefinedName, WorkbookReader } from '../model/workbook.ts'
import { renamedFunctions, sharedFunctions, vendorFunctions } from './ods-functions.data.ts'

const vendor = 'COM.MICROSOFT.'
const fromOpen: ReadonlyMap<string, string> = new Map([...renamedFunctions].map(([own, open]) => [open, own]))
export const openFunction = (own: string): string | undefined =>
  renamedFunctions.get(own) ?? (vendorFunctions.has(own) ? vendor + own : sharedFunctions.has(own) ? own : undefined)
export function ownFunction(open: string): string | undefined {
  const renamed = fromOpen.get(open)
  if (renamed !== undefined) return renamed
  if (!open.startsWith(vendor)) return sharedFunctions.has(open) ? open : undefined
  const own = open.slice(vendor.length)
  return vendorFunctions.has(own) ? own : undefined
}
const point = /^(?:\$?('(?:[^']|'')+'|[\p{L}\p{N}_.]+))?\.(\$?[A-Za-z]{1,3}\$?\d{1,7}|\$?[A-Za-z]{1,3}|\$?\d{1,7})$/u
const address =
  /^(?:\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})$/
function odsAddress(text: string, book: WorkbookReader): string | undefined {
  const [first = '', last, extra] = text.split(':')
  const a = point.exec(first),
    b = last === undefined ? undefined : point.exec(last)
  if (a === null || extra !== undefined || b === null || (b?.[1] !== undefined && b[1] !== a[1])) return undefined
  const word = a[1]
  const sheet = word?.startsWith("'") ? word.slice(1, -1).replaceAll("''", "'") : word
  if (sheet !== undefined && book.sheetNamed(sheet) === undefined) return undefined
  const spot = a[2] + (b === undefined ? '' : ':' + b[2])
  return address.test(spot) ? (sheet === undefined ? '' : quotedSheet(sheet) + '!') + spot : undefined
}
const sheetPart = (name: string) => '$' + quotedSheet(name)
function toAddress(token: Token): string | undefined {
  if (
    token.kind !== 'spot' ||
    token.sheet?.book !== undefined ||
    token.sheet?.last !== undefined ||
    !address.test(token.text)
  )
    return undefined
  const sheet = token.sheet === undefined ? '' : sheetPart(token.sheet.first)
  return sheet + '.' + token.text.replace(':', ':.')
}
function certified(token: Token, names: ReadonlySet<string>): boolean {
  switch (token.kind) {
    case 'word':
      return (
        token.sheet === undefined &&
        (token.called
          ? openFunction(token.text) !== undefined
          : /^(true|false)$/i.test(token.text) || names.has(token.text.toLowerCase()))
      )
    case 'number':
    case 'string':
    case 'space':
      return true
    case 'mark':
      return /^([-+*/^&=<>%(),]|>=|<=|<>)$/.test(token.text)
    case 'spot':
      return toAddress(token) !== undefined
    case 'table':
    case 'error':
    case 'reference':
      return false
  }
}
function tokens(text: string): readonly Token[] {
  try {
    return tokensIn(text)
  } catch (e) {
    if (e instanceof Unreadable) return []
    throw e
  }
}
function ownNames(piece: string): string | undefined {
  const called = /([A-Za-z_][\w.]*)(?=\s*\()/g,
    isKnown = [...piece.matchAll(called)].every(([name]) => ownFunction(name.toUpperCase()) !== undefined)
  return isKnown ? piece.replaceAll(called, (name) => ownFunction(name.toUpperCase()) ?? name) : undefined
}
const openErrors: ReadonlySet<ErrorCode> = new Set(['#DIV/0!', '#N/A', '#NAME?', '#NULL!', '#NUM!', '#REF!', '#VALUE!'])
export const openError = (error: ErrorCode): string | undefined => (openErrors.has(error) ? `of:=${error}` : undefined)
export const fromOpenError = (input: string): ErrorCode | undefined =>
  [...openErrors].find((error) => openError(error) === input)
export function fromOpenFormula(
  input: string,
  where: Where,
  names: ReadonlySet<string>,
  isMatrix: boolean,
): Formula | undefined {
  if (!input.startsWith('of:=') || input.length > 8192) return undefined
  const pieces = input.slice(4).match(/"(?:[^"]|"")*"|\[[^[\]]+\]|[^"[\]]+/g)
  if (pieces === null || pieces.join('') !== input.slice(4)) return undefined
  let source = '',
    refs = 0
  for (const piece of pieces) {
    if (piece.startsWith('[')) {
      const reference = odsAddress(piece.slice(1, -1), where.book)
      if (reference === undefined) return undefined
      source += reference
      refs++
    } else if (piece.startsWith('"')) source += piece
    else {
      if (/[!,{}']/u.test(piece)) return undefined
      const named = ownNames(piece)
      if (named === undefined) return undefined
      source += named.replaceAll(';', ',')
    }
  }
  const read = tokens(source)
  if (
    read.length === 0 ||
    read.some((t) => !certified(t, names)) ||
    read.filter((t) => t.kind === 'spot').length !== refs
  )
    return undefined
  const formula = readFormula(source, where)
  if (isRefusal(formula)) return undefined
  return formula.kind === 'dynamic' && !isMatrix ? { ...formula, kind: 'plain' } : formula
}
export function openFormula(formula: Formula, where: Where, names: ReadonlySet<string>): string | undefined {
  if (formula.kind !== 'plain' && formula.kind !== 'dynamic') return undefined
  const items = tokens(writeFormula(formula, where))
  if (items.length === 0) return undefined
  let text = 'of:='
  for (const item of items) {
    if (item.kind === 'reference' || !certified(item, names)) return undefined
    if (item.kind === 'spot') text += '[' + toAddress(item) + ']'
    else if (item.kind === 'word' && item.called) text += openFunction(item.text) ?? item.text
    else text += item.kind === 'mark' && item.text === ',' ? ';' : item.text
  }
  return text
}
export function readOdsNames(parent: Element, where: Where, note: (message: string) => void): DefinedName[] {
  const names: DefinedName[] = [],
    used = new Set<string>()
  for (const group of childrenOf(parent, 'table:named-expressions')) {
    for (const entry of group.children) {
      if (typeof entry === 'string') continue
      const name = entry.attributes['table:name'] ?? '',
        ref = entry.attributes['table:cell-range-address']
      const source = ref === undefined ? undefined : odsAddress(ref, where.book)
      const formula = source?.includes('!') === true ? readFormula(source, where) : undefined
      if (
        entry.name !== 'table:named-range' ||
        formula === undefined ||
        isRefusal(formula) ||
        whyBadName(name) !== undefined ||
        used.has(name.toLowerCase())
      ) {
        note('Only unique workbook names for ordinary sheet ranges were imported.')
        continue
      }
      names.push({ name: UserText.parse(name), hidden: false, means: storeFormula({ ...formula, kind: 'plain' }) })
      used.add(name.toLowerCase())
    }
  }
  return names
}
export function writeOdsNames(
  where: Where,
  note: (message: string) => void,
  include: (name: string) => void,
): Element | undefined {
  const entries: Element[] = []
  for (const entry of where.book.names) {
    const [first, ...other] = tokens(writeFormula(loadFormula(entry.means), where))
    const ref = first?.kind === 'spot' && first.sheet !== undefined ? toAddress(first) : undefined
    if (ref === undefined || other.length > 0 || entry.sheet !== undefined || entry.hidden) {
      note('Only visible workbook names for ordinary sheet ranges were exported.')
      continue
    }
    entries.push(
      element('table:named-range', {
        'table:name': entry.name,
        'table:base-cell-address': sheetPart(where.sheet.name) + '.$A$1',
        'table:cell-range-address': ref,
      }),
    )
    include(entry.name.toLowerCase())
  }
  return entries.length === 0 ? undefined : element('table:named-expressions', {}, entries)
}
