import { attempt } from '@office/ooxml'
import { Result, Schema } from 'effect'
import type { Reference } from '../model/cell.ts'
import { SheetId } from '../model/ids.ts'
import { laterFunctions, sheetFunctions } from './later-functions.data.ts'

export interface SheetWords {
  readonly book: string | undefined
  readonly first: string
  readonly last: string | undefined
}
export type Token =
  | { readonly kind: 'space' | 'number' | 'string' | 'error' | 'mark'; readonly text: string }
  | { readonly kind: 'spot'; readonly text: string; readonly sheet: SheetWords | undefined }
  | { readonly kind: 'word'; readonly text: string; readonly sheet: SheetWords | undefined; readonly called: boolean }
  | { readonly kind: 'table'; readonly text: string; readonly table: string }
  | { readonly kind: 'reference'; readonly reference: Reference }

const looksLikeCell = /^([A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*)$/,
  optional = /^_xlop\./i
const bound = '\u0001'
export const bindSheet = (id: SheetId): string => `${bound}${id}`
export const boundSheet = (name: string): SheetId | undefined =>
  name.startsWith(bound) ? SheetId.make(name.slice(1)) : undefined
const boundWord = String.raw`'${bound}([^']+)'!((?:\\|[A-Za-z_\u0080-\uffff])[\w.\\?\u0080-\uffff]*)`
export const withoutBound = (text: string, write: (id: SheetId, name: string) => string): string =>
  text.includes(bound)
    ? text.replace(new RegExp(boundWord, 'g'), (_, id: string, name: string) => write(SheetId.make(id), name))
    : text

export class Unreadable extends Schema.TaggedError<Unreadable, { readonly brand: unique symbol }>()('Unreadable', {
  message: Schema.String,
}) {}
export function unreadable(message: string): never {
  return Result.getOrThrow(Result.fail(new Unreadable({ message })))
}
export const reading = <T>(work: () => T): Result.Result<T, Unreadable> => attempt(work, Unreadable)

const sheetWord = '[\\w.\\u0080-\\uffff]+',
  cell = '\\$?[A-Za-z]{1,3}\\$?[0-9]{1,7}',
  column = '\\$?[A-Za-z]{1,3}',
  row = '\\$?[0-9]{1,7}',
  end = '(?![\\w.(\\[!?\\\\\\u0080-\\uffff])'
const pattern = `([ \\t\\r\\n\\u00a0]+)|("(?:[^"]|"")*")|(#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\\?|NUM!|N/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|UNKNOWN!|BUSY!|CONNECT!))|('(?:[^']|'')+'!|(?:\\[[^\\[\\]]+\\])(?:${sheetWord}(?::${sheetWord})?)?!|${sheetWord}(?::${sheetWord})?!)|(${cell}:${cell}${end}|${cell}${end}|${column}:${column}${end}|${row}:${row}${end})|((?:[0-9]+\\.?[0-9]*|\\.[0-9]+)(?:[eE][+-]?[0-9]+)?)|([A-Za-z_\\\\\\u0080-\\uffff][\\w.?\\\\\\u0080-\\uffff]*)|(<>|<=|>=|[-+*/^&=<>%(),:{};@#\\[])`

export function sheetWords(prefix: string): SheetWords {
  const quoted = prefix.startsWith("'"),
    inside = quoted ? prefix.slice(1, -2).replaceAll("''", "'") : prefix.slice(0, -1)
  const open = inside.indexOf('['),
    close = inside.lastIndexOf(']')
  const book = open >= 0 && close > open ? inside.slice(0, open) + inside.slice(open + 1, close) : undefined,
    names = book === undefined ? inside : inside.slice(close + 1)
  const colon = names.indexOf(':')
  return colon < 0
    ? { book, first: names, last: undefined }
    : { book, first: names.slice(0, colon), last: names.slice(colon + 1) }
}
function bracketEnd(text: string, start: number): number {
  let deep = 0
  for (let i = start; i < text.length; i++) {
    const c = text[i]
    if (c === "'") i++
    else if (c === '[') deep++
    else if (c === ']' && --deep === 0) return i + 1
  }
  unreadable('A bracket [ is not closed')
}
export function plainName(name: string): string {
  const upper = name.toUpperCase()
  if (upper.startsWith('_XLPM.')) return looksLikeCell.test(name.slice(6)) ? name : name.slice(6)
  if (upper.startsWith('_XLETA.')) return plainName(name.slice(7))
  if (!upper.startsWith('_XL') || upper.startsWith('_XLL.')) return name
  const bare = upper.replace(/^_XLFN\./, '').replace(/^_XLWS\./, '')
  return laterFunctions.has(bare) || sheetFunctions.has(bare) || bare === 'SINGLE' || bare === 'ANCHORARRAY'
    ? bare
    : name
}

const trimmedForms: ReadonlyMap<string, string> = new Map([
  ['_XLFN._TRO_LEADING', '1'],
  ['_XLFN._TRO_TRAILING', '2'],
  ['_XLFN._TRO_ALL', '3'],
])
const withoutTrimSigns = (text: string): string =>
  !/\.:|:\./.test(text)
    ? text
    : text.replace(
        /"(?:[^"]|"")*"|(?<![\w.\u0080-\uffff])((?:(?:(?<!')'(?:[^']|'')+'|[\w.\u0080-\uffff]+)!)?\$?(?:[A-Za-z]{1,3}\$?\d{1,7}|[A-Za-z]{1,3}|\d{1,7}))(\.?):(\.?)(\$?(?:[A-Za-z]{1,3}\$?\d{1,7}|[A-Za-z]{1,3}|\d{1,7}))(?![\w.(])/g,
        (all: string, from: string | undefined, first: string, last: string, to: string) => {
          if (from === undefined || (first === '' && last === '')) return all
          const which = (first === '' ? 0 : 1) + (last === '' ? 0 : 2)
          return `TRIMRANGE(${from}:${to},${which},${which})`
        },
      )
export function tokensIn(typed: string): readonly Token[] {
  const text = withoutTrimSigns(typed)
  const next = new RegExp(pattern, 'gy'),
    found: Token[] = []
  let at = 0,
    sheet: SheetWords | undefined
  while (at < text.length) {
    next.lastIndex = at
    const m = next.exec(text)
    if (m === null) unreadable(`This cannot be read: ${text.slice(at, at + 20)}`)
    const all = m[0]
    at += all.length
    if (sheet !== undefined && m[3] === undefined && m[5] === undefined && m[7] === undefined)
      unreadable('A cell, a range or a name is missing after the name of a sheet')
    if (m[1] !== undefined) found.push({ kind: 'space', text: all })
    else if (m[2] !== undefined) found.push({ kind: 'string', text: all })
    else if (m[3] !== undefined) found.push({ kind: 'error', text: all })
    else if (m[4] !== undefined) {
      const before = found.at(-1)
      if (before?.kind === 'error') unreadable('A sheet cannot follow an error')
      sheet = sheetWords(all)
      continue
    } else if (m[5] !== undefined) {
      if (found.at(-1)?.kind !== 'error') found.push({ kind: 'spot', text: all, sheet })
    } else if (m[6] !== undefined) found.push({ kind: 'number', text: all })
    else if (m[7] !== undefined) {
      const after = text[at]
      if (after === '[') {
        const close = bracketEnd(text, at)
        found.push({ kind: 'table', table: all, text: text.slice(at + 1, close - 1) })
        at = close
      } else if (after === '(') found.push({ kind: 'word', text: calledName(all), sheet, called: true })
      else if (optional.test(all)) found.push({ kind: 'table', table: '', text: all.slice(6) })
      else
        found.push({
          kind: 'word',
          text: sheet === undefined && /^(true|false)$/i.test(all) ? all.toUpperCase() : plainName(all),
          sheet,
          called: false,
        })
    } else if (all === '[') {
      const close = bracketEnd(text, at - 1)
      found.push({ kind: 'table', table: '', text: text.slice(at, close - 1) })
      at = close
    } else found.push({ kind: 'mark', text: all })
    sheet = undefined
  }
  if (sheet !== undefined) unreadable('A cell, a range or a name is missing after the name of a sheet')
  return withoutFileForms(withTrims(found))
}
const calledName = (name: string): string => {
  const plain = plainName(name)
  return /^_{1,2}xl/i.test(plain) ? plain : /[a-z]/.test(plain) ? plain.toUpperCase() : plain
}

const isMark = (t: Token | undefined, text: string): boolean => t?.kind === 'mark' && t.text === text
export function closeOf(tokens: readonly Token[], open: number): number {
  let deep = 0
  for (let i = open; i < tokens.length; i++) {
    if (isMark(tokens[i], '(')) deep++
    else if (isMark(tokens[i], ')') && --deep === 0) return i
  }
  return tokens.length
}
function withTrims(tokens: readonly Token[]): readonly Token[] {
  if (!tokens.some((t) => t.kind === 'word' && trimmedForms.has(t.text.toUpperCase()))) return tokens
  const ends = new Map<number, string>()
  return tokens.flatMap((t, i): readonly Token[] => {
    const which = t.kind === 'word' && t.called ? trimmedForms.get(t.text.toUpperCase()) : undefined,
      end = ends.get(i)
    if (which !== undefined && t.kind === 'word') {
      ends.set(closeOf(tokens, i + 1), which)
      return [{ ...t, text: 'TRIMRANGE' }]
    }
    return end === undefined
      ? [t]
      : [
          { kind: 'mark', text: ',' },
          { kind: 'number', text: end },
          { kind: 'mark', text: ',' },
          { kind: 'number', text: end },
          t,
        ]
  })
}
function withoutFileForms(tokens: readonly Token[]): readonly Token[] {
  const at = tokens.findIndex(
      (t) => t.kind === 'word' && t.called && (t.text === 'SINGLE' || t.text === 'ANCHORARRAY'),
    ),
    form = tokens[at]
  if (form?.kind !== 'word') return tokens
  const close = closeOf(tokens, at + 1),
    inside = withoutFileForms(tokens.slice(at + 2, close)),
    rest = withoutFileForms(tokens.slice(close + 1)),
    before = tokens.slice(0, at)
  if (form.text === 'ANCHORARRAY') return [...before, ...inside, { kind: 'mark', text: '#' }, ...rest]
  const whole =
    inside.length === 1 ||
    (isMark(inside[0], '(') && closeOf(inside, 0) === inside.length - 1) ||
    (inside[0]?.kind === 'word' && inside[0].called && closeOf(inside, 1) === inside.length - 1)
  return [
    ...before,
    { kind: 'mark', text: '@' },
    ...(whole ? inside : [{ kind: 'mark', text: '(' } as const, ...inside, { kind: 'mark', text: ')' } as const]),
    ...rest,
  ]
}
