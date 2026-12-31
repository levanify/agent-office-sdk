import { Result } from 'effect'
import { unreadable, reading } from './formula-tokens.ts'

export const tableRows = ['all', 'headers', 'data', 'totals', 'this row'] as const
export type TableRows = (typeof tableRows)[number]
export interface TableWords {
  readonly rows: readonly TableRows[]
  readonly from: string | undefined
  readonly to: string | undefined
}
export const wholeTable: Readonly<TableWords> = { rows: [], from: undefined, to: undefined }

const plain = (text: string): string => text.replace(/'(.)/g, '$1'),
  escaped = (name: string): string => name.replace(/['[\]#@]/g, "'$&")
const isRows = (text: string): TableRows | undefined => {
  const wanted = text.trim().toLowerCase()
  return tableRows.find((r) => `#${r}` === wanted)
}
function inBrackets(text: string): readonly string[] {
  const found: string[] = []
  let start = -1
  for (let i = 0; i < text.length; i++) {
    const c = text[i]
    if (c === "'") i++
    else if (c === '[') {
      if (start >= 0) unreadable('Too many brackets in a reference to a table')
      start = i + 1
    } else if (c === ']') {
      found.push(text.slice(start, i))
      start = -1
    } else if (start < 0 && c !== undefined && !/[,:\s]/.test(c)) unreadable('A column is missing its brackets')
    else if (start < 0 && c === ':') found.push(':')
  }
  return found
}
export function readTableWords(text: string): TableWords {
  const inside = text.trim()
  if (inside === '') return wholeTable
  if (inside.startsWith('@')) {
    const rest = readTableWords(inside.slice(1))
    if (rest.rows.length > 0) unreadable('The sign @ already says which row')
    return { ...rest, rows: ['this row'] }
  }
  if (!inside.startsWith('[')) {
    const rows = isRows(inside),
      name = rows === undefined ? plain(text) : undefined
    return { rows: rows === undefined ? [] : [rows], from: name, to: name }
  }
  const rows: TableRows[] = [],
    columns: string[] = []
  let ranged = false
  for (const part of inBrackets(inside)) {
    const one = part === ':' ? undefined : isRows(part)
    if (part === ':') ranged = true
    else if (one !== undefined) rows.push(one)
    else columns.push(plain(part))
  }
  if (columns.length > 2 || (columns.length === 2) !== ranged)
    unreadable('A reference to a table takes one column, or two with : between them')
  return { rows, from: columns[0], to: columns[1] ?? columns[0] }
}
export function tableIn(text: string): { readonly name: string; readonly words: TableWords } | undefined {
  const m = /^([\p{L}_\\][\p{L}\p{N}_.\\]*)(?:\[(.*)\])?$/su.exec(text)
  if (m === null) return undefined
  return Result.getOrUndefined(reading(() => ({ name: m[1] ?? '', words: readTableWords(m[2] ?? '') })))
}
const simple = /^[\p{L}\p{N}_.]+$/u
export function writeTableWords({ rows, from, to }: TableWords, as: 'shown' | 'file'): string {
  const columns =
    from === undefined || to === undefined
      ? undefined
      : from === to
        ? `[${escaped(from)}]`
        : `[${escaped(from)}]:[${escaped(to)}]`
  if (as === 'shown' && rows.length === 1 && rows[0] === 'this row')
    return from === undefined ? '[@]' : from === to && simple.test(from) ? `[@${from}]` : `[@${columns ?? ''}]`
  if (rows.length === 0) return columns === undefined ? '[]' : from === to ? columns : `[${columns}]`
  const words = rows.map((r) => `[#${r.replace(/(^|\s)\w/g, (c) => c.toUpperCase())}]`)
  return rows.length === 1 && columns === undefined
    ? (words[0] ?? '[]')
    : `[${[...words, ...(columns === undefined ? [] : [columns])].join(',')}]`
}
