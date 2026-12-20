import { child, everyElement } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import { fieldName, fieldWords, type Field } from './inline.ts'
import { idOf, isOn } from './tree.ts'

export type PageOf = (block: BlockId) => string | undefined
type Asking = Pick<Field, 'code' | 'start'>
export type LiveField = (field: Asking, stored: string) => string | undefined
const isWaiting = (stored: string): boolean => stored.trim() === '' || stored.trim() === '?'
const isPlain = ({ code }: Asking): boolean => !/\\p\b|\\#|\\\*\s*(?!MERGEFORMAT|CHARFORMAT)/i.test(code)
export const fieldLocked = (field: Asking): boolean => isOn(field.start.attributes['w:fldLock'] ?? '0')
export const bookmarkAsked = (field: Asking, stored: string): string | undefined => (fieldName(field.code) === 'PAGEREF' && (isWaiting(stored) || isPlain(field)) ? fieldWords(field.code)[1] : undefined)
export const countsByChapter = (doc: DocReader): boolean => doc.sections.some((s) => child(s.properties, 'w:pgNumType')?.attributes['w:chapStyle'] !== undefined)
export function bookmarkHomes(doc: DocReader): ReadonlyMap<string, BlockId> {
  const out = new Map<string, BlockId>()
  for (const p of doc.paragraphs) { const id = doc.holds(p).bookmarks ? idOf(p) : undefined; if (id !== undefined) for (const e of everyElement(p)) if (e.name === 'w:bookmarkStart') out.set(e.attributes['w:name'] ?? '', id) }
  return out
}
export function livePages(doc: DocReader, pageOf: PageOf, count?: number): LiveField {
  const byChapter = countsByChapter(doc), homes = byChapter ? undefined : bookmarkHomes(doc)
  return (field, stored) => {
    if (fieldLocked(field)) return undefined
    if (fieldName(field.code) === 'NUMPAGES') return count === undefined ? undefined : String(count)
    const home = homes?.get(bookmarkAsked(field, stored) ?? '')
    return home === undefined ? undefined : pageOf(home)
  }
}
