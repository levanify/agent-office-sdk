import { textOfBytes, unpackFiles } from '@office/ooxml'
import { z } from 'zod'
import { bytesAt } from '../access/marked-files.ts'
import { idIn, listIn, type Caller } from './test-office.ts'

const plain = z.union([z.string(), z.number(), z.boolean(), z.null()])
const Cell = z.looseObject({
  value: plain.optional(),
  shown: z.string().optional(),
  lastKnown: plain.optional(),
  error: z.string().optional(),
})
const Said = z.looseObject({ place: z.string(), text: z.string() }),
  Part = z.looseObject({ place: z.string(), title: z.string() }),
  Remark = z.looseObject({ text: z.string(), open: z.boolean(), place: z.string() })
const Source = z.looseObject({
  place: z.string(),
  state: z.string().optional(),
  value: z.string().optional(),
  from: z.string(),
})
export const Item = z.looseObject({ id: z.string(), type: z.string(), title: z.string() })
export interface Line {
  readonly place: string
  readonly text: string
}

const most = 200
async function everyPage<T>(
  ask: (after: object) => Promise<Readonly<Record<string, unknown>>>,
  field: string,
  one: z.ZodType<T>,
): Promise<readonly T[]> {
  const all: T[] = []
  for (let after: object = {}; ;) {
    const reply = await ask(after),
      next = reply['next']
    all.push(...listIn(reply, field, one))
    if (typeof next !== 'string') return all
    after = { after: next }
  }
}
const shownIn = ({ shown, value, lastKnown, error }: z.infer<typeof Cell>): string =>
  shown ?? error ?? String(value ?? lastKnown ?? '')
export async function linesOf(who: Caller, id: string, type: string, more: object = {}): Promise<readonly Line[]> {
  if (type !== 'spreadsheet')
    return (
      await everyPage((after) => who.do('fetch', { id, what: 'content', limit: most, ...more, ...after }), 'text', Said)
    ).flatMap(({ place, text }) => text.split('\n').map((line) => ({ place, text: line.replaceAll('\uFFFC', '') })))
  const sheets = (
      await everyPage(
        (after) => who.do('fetch', { id, what: 'outline', limit: most, ...more, ...after }),
        'outline',
        Part,
      )
    )
      .filter((p) => p.title.startsWith('Sheet with'))
      .map((p) => p.place),
    all: Line[] = []
  for (const place of sheets) {
    const rows = await everyPage(
      (after) => who.do('fetch', { id, what: 'content', place, limit: most, ...more, ...after }),
      'cells',
      z.array(Cell),
    )
    all.push(
      ...rows.map((row) => ({
        place,
        text: row
          .map(shownIn)
          .join(' | ')
          .replace(/( \| )+$/, ''),
      })),
    )
  }
  return all
}
export const remarksOf = (who: Caller, id: string) =>
  everyPage((after) => who.do('fetch', { id, what: 'comments', limit: most, ...after }), 'comments', Remark)
export const sourcesOf = (who: Caller, id: string) =>
  everyPage((after) => who.do('fetch', { id, what: 'trace', limit: most, ...after }), 'sources', Source)
export const itemsIn = (who: Caller, id: string) =>
  everyPage((after) => who.do('fetch', { id, what: 'items', limit: most, ...after }), 'items', Item)
export async function savedParts(who: Caller, id: string): Promise<ReadonlyMap<string, string>> {
  const files = unpackFiles(await bytesAt(await who.do('download', { id, format: 'office' })))
  return new Map(
    [...files].filter(([path]) => /\.(xml|rels)$/.test(path)).map(([path, bytes]) => [path, textOfBytes(bytes)]),
  )
}
const byChance: readonly RegExp[] = [
  /(?<=slide-|chart-|notes-|master-|layout-|theme-|workbook-|rIdChart|footer|header|_Toc)[A-Za-z0-9]{20,22}(?:-\d+)?/g,
  /\b(?<=(?:id|spid|shapeId|idx)=")\d{5,10}(?=")/g,
  /(?<=\[")\d{5,10}(?=",")/g,
  /\br(?=[a-z]*\d)[0-9a-z]{5,16}(?=")/g,
  /(?<=")[0-9A-F]{8}(?=")/g,
  /(?<=val=")\d{8,10}(?=")/g,
]
const unnamed = (text: string): string => byChance.reduce((all, pattern) => all.replace(pattern, 'x'), text)
const listed = (path: string, text: string): string =>
  /\.rels$|^\[Content_Types\]/.test(path)
    ? text
        .replace(/ Id="[^"]*"/g, '')
        .split(/(?=<(?:Relationship|Override|Default) |<\/)/)
        .toSorted()
        .join('')
    : path === 'customXml/item1.xml'
      ? text
          .replace(/\b[a-z]_[A-Za-z0-9]{20,}/g, 'x')
          .split(/[{}[\],]+/)
          .toSorted()
          .join(' ')
      : text
export function withoutChance([path, text]: readonly [string, string]): string {
  const ids = new Map<string, number>()
  const stable = text.replace(
    /(<a16:(?:rowId|colId)\b[^>]*\bval=")(\d{1,10})(?=")/g,
    (_match, start: string, value: string) => {
      const index = ids.get(value) ?? ids.size + 1
      ids.set(value, index)
      return start + 'table-' + index
    },
  )
  return `${unnamed(path)} ${listed(path, unnamed(stable))}`
}
export const comparableParts = (files: ReadonlyMap<string, string>): readonly string[] =>
  [...files].map(withoutChance).toSorted()
export async function stateOf(who: Caller, id: string, type: string): Promise<unknown> {
  const outline = await who.do('fetch', { id, what: 'outline' })
  return {
    title: idIn(outline, 'title'),
    outline: outline['outline'],
    lines: await linesOf(who, id, type),
    remarks: await remarksOf(who, id),
    sources: await sourcesOf(who, id),
    saved: comparableParts(await savedParts(who, id)),
  }
}
const names = /\b(?:[a-z]{1,2}_[A-Za-z0-9]{8,}|o_[a-z0-9]{8,})\b|\{[0-9A-F]{8}-[0-9A-F-]{27}\}/gi,
  times = /\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?Z?/g,
  addresses = /http:\/\/127\.0\.0\.1:\d+/g
export function alike(): (value: unknown) => string {
  const known = new Map<string, string>()
  const named = (id: string): string => {
    const its = known.get(id) ?? `<${id.startsWith('{') ? 'guid' : (id.split('_')[0] ?? '')} ${known.size + 1}>`
    known.set(id, its)
    return its
  }
  return (value) =>
    JSON.stringify(
      value,
      (key, each: unknown) =>
        ['generation', 'seen', 'request', 'expires'].includes(key)
          ? undefined
          : key === 'results' || key === 'files'
            ? z
                .array(Item)
                .parse(each)
                .toSorted((a, b) => a.title.localeCompare(b.title))
            : each,
      1,
    )
      .replace(/key=ek_\w+/g, 'key')
      .replace(names, named)
      .replace(/(?<=\/d)\d{5,10}\b/g, 'x')
      .replace(times, 'a time')
      .replace(addresses, 'here')
}
