import { textOfBytes, unpackFiles } from '@office/ooxml'
import { z } from 'zod'
import { bytesAt } from '../access/marked-files.ts'
import { idIn, listIn, type Caller } from './test-office.ts'

const Cell = z.looseObject({ value: z.unknown().optional(), shown: z.string().optional(), lastKnown: z.unknown().optional(), error: z.string().optional() })
const Said = z.looseObject({ place: z.string(), text: z.string() }), Part = z.looseObject({ place: z.string(), title: z.string() }), Remark = z.looseObject({ text: z.string(), open: z.boolean(), place: z.string() })
const Source = z.looseObject({ place: z.string(), state: z.string().optional(), value: z.string().optional(), from: z.string() })
export const Item = z.looseObject({ id: z.string(), type: z.string(), title: z.string() })
export interface Line { readonly place: string; readonly text: string }

const most = 200
async function everyPage<T>(ask: (after: object) => Promise<Readonly<Record<string, unknown>>>, field: string, one: z.ZodType<T>): Promise<readonly T[]> {
  const all: T[] = []
  for (let after: object = {}; ;) {
    const reply = await ask(after), next = reply['next']
    all.push(...listIn(reply, field, one))
    if (typeof next !== 'string') return all
    after = { after: next }
  }
}
const shownIn = ({ shown, value, lastKnown, error }: z.infer<typeof Cell>): string => shown ?? error ?? (value === undefined || value === null ? typeof lastKnown === 'string' || typeof lastKnown === 'number' ? String(lastKnown) : '' : String(value))
export async function linesOf(who: Caller, id: string, type: string, more: object = {}): Promise<readonly Line[]> {
  if (type !== 'spreadsheet') return (await everyPage((after) => who.do('fetch', { id, what: 'content', limit: most, ...more, ...after }), 'text', Said)).flatMap(({ place, text }) => text.split('\n').map((line) => ({ place, text: line.replaceAll('\uFFFC', '') })))
  const sheets = (await everyPage((after) => who.do('fetch', { id, what: 'outline', limit: most, ...more, ...after }), 'outline', Part)).filter((p) => p.title.startsWith('Sheet with')).map((p) => p.place), all: Line[] = []
  for (const place of sheets) {
    const rows = await everyPage((after) => who.do('fetch', { id, what: 'content', place, limit: most, ...more, ...after }), 'cells', z.array(Cell))
    all.push(...rows.map((row) => ({ place, text: row.map(shownIn).join(' | ').replace(/( \| )+$/, '') })))
  }
  return all
}
export const remarksOf = (who: Caller, id: string) => everyPage((after) => who.do('fetch', { id, what: 'comments', limit: most, ...after }), 'comments', Remark)
export const sourcesOf = (who: Caller, id: string) => everyPage((after) => who.do('fetch', { id, what: 'trace', limit: most, ...after }), 'sources', Source)
export const itemsIn = (who: Caller, id: string) => everyPage((after) => who.do('fetch', { id, what: 'items', limit: most, ...after }), 'items', Item)
export async function savedParts(who: Caller, id: string): Promise<ReadonlyMap<string, string>> {
  const files = unpackFiles(await bytesAt(await who.do('download', { id, format: 'office' })))
  return new Map([...files].filter(([path]) => /\.(xml|rels)$/.test(path)).map(([path, bytes]) => [path, textOfBytes(bytes)]))
}
export async function stateOf(who: Caller, id: string, type: string): Promise<unknown> {
  const outline = await who.do('fetch', { id, what: 'outline' })
  return { title: idIn(outline, 'title'), outline: outline['outline'], lines: await linesOf(who, id, type), remarks: await remarksOf(who, id), sources: await sourcesOf(who, id), saved: Object.fromEntries(await savedParts(who, id)) }
}
const names = /\b(?:[a-z]{1,2}_[A-Za-z0-9]{8,}|o_[a-z0-9]{8,})\b|\{[0-9A-F]{8}-[0-9A-F-]{27}\}/gi, times = /\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?Z?/g, addresses = /http:\/\/127\.0\.0\.1:\d+/g
export function alike(): (value: unknown) => string {
  const known = new Map<string, string>()
  const named = (id: string): string => { const its = known.get(id) ?? `<${id.split('_')[0] ?? ''} ${known.size + 1}>`; known.set(id, its); return its }
  return (value) => JSON.stringify(value, (key, each: unknown) => (['generation', 'seen', 'request', 'expires'].includes(key) ? undefined : each), 1).replace(/key=ek_\w+/g, 'key').replace(names, named).replace(times, 'a time').replace(addresses, 'here')
}
