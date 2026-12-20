import { refuse } from '@office/core'
import { lower } from '@office/draw'
import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import { Unreadable } from '../calculator/formula-tokens.ts'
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

function parametersOf(entry: DefinedName): readonly string[] | undefined {
  if (entry.hidden || versionedFunction(entry.name)) return undefined
  try {
    const tree = treeFrom(tokensOf(loadFormula(entry.means)))
    if (tree.kind !== 'call' || tree.name.toUpperCase() !== 'LAMBDA' || tree.inputs.length === 0) return undefined
    const parameters = tree.inputs.slice(0, -1).flatMap((item) => item.kind === 'name' ? [item.name] : [])
    return parameters.length === tree.inputs.length - 1 ? parameters : undefined
  } catch (error) {
    if (error instanceof Unreadable) return undefined
    throw error
  }
}

export function namedFunctions(book: WorkbookReader): readonly NamedFunction[] {
  return book.names.flatMap((entry) => {
    const parameters = parametersOf(entry), sheet = entry.sheet === undefined ? book.sheets[0] : book.sheet(entry.sheet)
    if (sheet === undefined || parameters === undefined) return []
    const means = '=' + writeFormula(loadFormula(entry.means), { book, sheet }).replace(/^=/, '')
    return [{ name: entry.name, parameters, means, ...(entry.sheet === undefined ? {} : { sheet: sheet.name }) }]
  })
}

export function functionToImport(book: WorkbookReader, destination: WorkbookReader, name: string, options: FunctionImport) {
  const scope = options.sheet === undefined ? undefined : book.sheetNamed(options.sheet)
  if (options.sheet !== undefined && scope === undefined) return refuse('invalid', 'Choose an existing source sheet')
  const entry = book.names.find((n) => lower(n.name) === lower(name) && n.sheet === scope?.id)
  if (entry === undefined || parametersOf(entry) === undefined) return refuse('invalid', 'Select a visible named LAMBDA in the source workbook')
  const map = (from: string) => destination.sheetNamed(options.sheets !== undefined && Object.hasOwn(options.sheets, from) ? options.sheets[from] ?? from : from)
  const local = scope === undefined ? undefined : map(scope.name)
  if (scope !== undefined && local === undefined) return refuse('invalid', 'Map the local name to an existing sheet')
  const pieces: string[] = []
  for (const part of loadFormula(entry.means).parts) {
    if (typeof part === 'string') { pieces.push(part); continue }
    const source = part.sheet === undefined ? scope ?? book.sheets[0] : book.sheet(part.sheet)
    if (source === undefined || part.lastSheet !== undefined) return refuse('unsupported', 'Import a function with references to individual sheets')
    const target = map(source.name)
    if (target === undefined) return refuse('invalid', 'Map the sheet ' + source.name + ' before importing this function')
    const address = writeReference(book, source, { ...part, sheet: undefined })
    if (address === '#REF!') return refuse('deleted', 'A referenced cell is missing in the source workbook')
    pieces.push(quotedSheet(target.name) + '!' + address)
  }
  return { edit: 'setName', name: entry.name, means: '=' + pieces.join('').replace(/^=/, ''), onConflict: options.onConflict ?? 'refuse', ...(local === undefined ? {} : { sheet: local.name }) }
}
