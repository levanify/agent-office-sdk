import { Result } from 'effect'
import { inspectRegistration } from '../calculator/registered-expression.ts'
import { calledIn } from '../calculator/error-flow.ts'
import { movingReads } from '../file/excel-functions.data.ts'
import { refuse } from '@office/core'
import { lower } from '@office/draw'
import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import { reading } from '../calculator/formula-tokens.ts'
import { tokensOf, treeFrom } from '../calculator/formula-tree.ts'
import { writeReference } from '../calculator/formula-reference.ts'
import { versionedFunction } from '../calculator/named-in.ts'
import { quotedSheet } from '../model/address.ts'
import type { DefinedName, WorkbookReader } from '../model/workbook.ts'

export interface NamedFunction {
  readonly name: string
  readonly parameters: readonly string[]
  readonly means: string
  readonly sheet?: string
}
export interface FunctionImport {
  readonly sheets?: Readonly<Record<string, string>>
  readonly sheet?: string
  readonly onConflict?: 'refuse' | 'replace'
}

export interface PortableFunction {
  readonly name: string
  readonly parameters: readonly string[]
  readonly sheet?: string | undefined
  readonly parts: readonly (string | { readonly sheet: string; readonly address: string })[]
}
export function registrationOf(entry: DefinedName) {
  if (entry.hidden || entry.sheet !== undefined || !versionedFunction(entry.name)) return undefined
  const parts = loadFormula(entry.means).parts
  return parts.length === 1 && typeof parts[0] === 'string' ? inspectRegistration(entry.name, parts[0]) : undefined
}
export function portableFunction(book: WorkbookReader, entry: DefinedName): PortableFunction | null | undefined {
  if (entry.hidden || versionedFunction(entry.name)) return null
  const formula = loadFormula(entry.means)
  const given = reading(() => {
    const tokens = tokensOf(formula),
      tree = treeFrom(tokens)
    if (tree.kind !== 'call' || tree.name !== 'LAMBDA')
      return tokens.some((token) => token.kind === 'word' && token.called && token.text === 'LAMBDA') ? null : undefined
    const home = entry.sheet === undefined ? book.sheets[0] : book.sheet(entry.sheet)
    if (home === undefined || (entry.sheet !== undefined && home.visibility !== 'visible') || tree.inputs.length === 0)
      return null
    const parameters = tree.inputs
      .slice(0, -1)
      .flatMap((input) => (input.kind === 'name' && input.sheet === undefined ? [input.name] : []))
    if (
      parameters.length !== tree.inputs.length - 1 ||
      parameters.some((name) => name.length > 300) ||
      entry.name.length > 300
    )
      return null
    if (
      tokens.some(
        (token) =>
          token.kind === 'table' ||
          token.kind === 'spot' ||
          (token.kind === 'word' && (token.sheet !== undefined || (token.called && movingReads.has(token.text)))),
      )
    )
      return null
    if (
      calledIn(formula, { ...book, names: [], sheets: [] }, home.id, entry.name).some(
        (call) => call.kind !== 'function',
      )
    )
      return null
    const parts: PortableFunction['parts'][number][] = []
    let size = 1
    for (const part of formula.parts) {
      if (typeof part === 'string') {
        if (part.length > 0) parts.push(part)
        size += part.length
      } else {
        const source = part.sheet === undefined ? home : book.sheet(part.sheet)
        if (source === undefined || source.visibility !== 'visible' || part.lastSheet !== undefined) return null
        const address = writeReference(book, source, { ...part, sheet: undefined })
        if (address === '#REF!') return null
        parts.push({ sheet: source.name, address })
        size += quotedSheet(source.name).length + 1 + address.length
      }
    }
    if (size > 8000) return null
    return { name: entry.name, parameters, parts, ...(entry.sheet === undefined ? {} : { sheet: home.name }) }
  })
  return Result.getOrElse(given, () => null)
}
export function namedFunctions(book: WorkbookReader): readonly NamedFunction[] {
  return book.names.flatMap((entry) => {
    const item = portableFunction(book, entry),
      sheet = entry.sheet === undefined ? book.sheets[0] : book.sheet(entry.sheet)
    if (sheet === undefined || !item) return []
    const means = '=' + writeFormula(loadFormula(entry.means), { book, sheet }).replace(/^=/, '')
    return [
      {
        name: item.name,
        parameters: item.parameters,
        means,
        ...(entry.sheet === undefined ? {} : { sheet: sheet.name }),
      },
    ]
  })
}

export function functionToImport(
  book: WorkbookReader,
  destination: WorkbookReader,
  name: string,
  options: FunctionImport,
) {
  const scope = options.sheet === undefined ? undefined : book.sheetNamed(options.sheet)
  if (options.sheet !== undefined && scope === undefined) return refuse('invalid', 'Choose an existing source sheet')
  const entry = book.names.find((n) => lower(n.name) === lower(name) && n.sheet === scope?.id)
  const item =
    entry === undefined || entry.hidden || versionedFunction(entry.name) ? undefined : portableFunction(book, entry)
  if (item === undefined) return refuse('invalid', 'Select a visible named LAMBDA in the source workbook')
  if (item === null)
    return refuse('unsupported', 'Choose a standalone function with direct references to visible sheets')
  return mappedFunction(destination, item, options)
}

export function mappedFunction(destination: WorkbookReader, item: PortableFunction, options: FunctionImport) {
  const map = (from: string) =>
    destination.sheetNamed(
      options.sheets !== undefined && Object.hasOwn(options.sheets, from) ? (options.sheets[from] ?? from) : from,
    )
  const local = item.sheet === undefined ? undefined : map(item.sheet)
  if (item.sheet !== undefined && local === undefined)
    return refuse('invalid', 'Map the local name to an existing sheet')
  const pieces: string[] = []
  for (const part of item.parts) {
    if (typeof part === 'string') {
      pieces.push(part)
      continue
    }
    const target = map(part.sheet)
    if (!target) return refuse('invalid', 'Map the sheet ' + part.sheet + ' before importing this function')
    pieces.push(quotedSheet(target.name) + '!' + part.address)
  }
  return {
    edit: 'setName',
    name: item.name,
    means: '=' + pieces.join('').replace(/^=/, ''),
    onConflict: options.onConflict ?? 'refuse',
    ...(local === undefined ? {} : { sheet: local.name }),
  }
}
