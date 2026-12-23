import { textOfBytes } from '@office/ooxml'

export interface RtfWord {
  readonly word: string
  readonly value: number | undefined
}
export interface RtfGroup {
  readonly items: readonly RtfItem[]
}
export type RtfItem = string | RtfWord | RtfGroup

export function readRtf(bytes: Uint8Array): RtfGroup {
  const source = textOfBytes(bytes),
    token = /\\'([0-9a-f]{2})|\\([a-z]+)(-?\d+)? ?|\\([^a-z\d])|([{}])|([^\\{}\r\n]+)|[\r\n]+/gy
  const open: RtfItem[][] = [[]]
  let skip = 0
  const add = (item: RtfItem): void => {
    const last = open.at(-1)
    if (last === undefined) throw new Error('Unbalanced RTF')
    last.push(item)
  }
  const say = (text: string): void => {
    const kept = text.slice(Math.min(skip, text.length))
    skip -= text.length - kept.length
    if (kept !== '') add(kept)
  }
  for (let at = 0; at < source.length; at = token.lastIndex) {
    token.lastIndex = at
    const found = token.exec(source)
    if (found === null) throw new Error(`Unreadable RTF at ${at}`)
    const [, hex, word, value, sign, brace, text] = found
    if (hex !== undefined) say(String.fromCharCode(Number.parseInt(hex, 16)))
    else if (word === 'u') {
      add(String.fromCharCode((Number(value) + 65_536) % 65_536))
      skip = 1
    } else if (word !== undefined) add({ word, value: value === undefined ? undefined : Number(value) })
    else if (sign === '*') add({ word: '*', value: undefined })
    else if (sign !== undefined) say(sign)
    else if (brace === '{') open.push([])
    else if (brace === '}') {
      const items = open.pop() ?? []
      add({ items })
    } else if (text !== undefined) say(text)
  }
  const [only, ...rest] = open[0] ?? []
  if (open.length !== 1 || rest.length > 0 || only === undefined || typeof only === 'string' || !('items' in only))
    throw new Error('RTF needs one closed group')
  return only
}
export function* rtfGroups(group: RtfGroup): Generator<RtfGroup> {
  yield group
  for (const item of group.items) if (typeof item !== 'string' && 'items' in item) yield* rtfGroups(item)
}
export const rtfWords = (group: RtfGroup, word: string): readonly RtfWord[] =>
  group.items.flatMap((item) =>
    typeof item === 'string' ? [] : 'items' in item ? rtfWords(item, word) : item.word === word ? [item] : [],
  )
function* everyWord(group: RtfGroup): Generator<string> {
  for (const item of group.items)
    if (typeof item !== 'string') {
      if ('word' in item) yield item.word
      else yield* everyWord(item)
    }
}
export function rtfRows(group: RtfGroup, asked: readonly string[]): readonly (readonly string[])[] {
  const rows: string[][] = []
  let row = new Set<string>()
  for (const word of everyWord(group)) {
    if (asked.includes(word)) row.add(word)
    if (word !== 'row') continue
    rows.push([...row])
    row = new Set()
  }
  return rows
}
export const hasWord = (group: RtfGroup, word: string): boolean =>
  group.items.some((item) => typeof item !== 'string' && 'word' in item && item.word === word)
const quiet = ['*', 'fonttbl', 'colortbl', 'stylesheet', 'pict', 'listtext', 'footnote', 'header', 'footer'] as const
const marks: ReadonlyMap<string, string> = new Map([
  ['tab', '\t'],
  ['line', '\n'],
  ['par', '\n'],
  ['cell', '\n'],
  ['nestcell', '\n'],
])
export const rtfText = (group: RtfGroup, withQuiet = false): string =>
  group.items
    .map((item) => {
      if (typeof item === 'string') return item
      if ('word' in item) return marks.get(item.word) ?? ''
      return !withQuiet && quiet.some((word) => hasWord(item, word)) ? '' : rtfText(item, withQuiet)
    })
    .join('')
