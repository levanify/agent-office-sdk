import { partsOf } from '@office/core'
import type { DocReader } from '../model/doc.ts'
import { headingPath, headingsOf } from '../model/headings.ts'
import { wordsIn } from './block-words.ts'
import { everyEntry, type TextEntry } from './content.ts'
import { readerFor } from './for-role.ts'
import type { PageNumbers } from './outline.ts'

export interface Entry { readonly place: string; readonly shownAt: string; readonly title: string; readonly text: string; readonly role: 'viewer' | 'commenter' | 'editor' }
const inParts = (e: Entry): readonly Entry[] => partsOf(e.text, e.place).map((part) => ({ ...e, ...part }))
function titled(doc: DocReader): (e: TextEntry) => string {
  const all = headingsOf(doc), starts = new Map(all.map((h) => [String(h.block), headingPath(all, h)])), under = new Map<string, string>()
  let now = ''
  for (const b of doc.blocks) { now = starts.get(b.id) ?? now; under.set(b.id, now) }
  return (e) => { const own = under.get(e.id.split('/')[0] ?? ''); return own === undefined || own === '' || own.startsWith('k_') ? e.place : own }
}
export function searchEntries(doc: DocReader, pages?: PageNumbers): readonly Entry[] {
  const shown = readerFor(doc, 'commenter'), texts = [...everyEntry(shown, pages)].filter((t) => wordsIn(t.text) !== ''), known = new Map(texts.map((t) => [t.id, t.text])), title = titled(shown), full = shown === doc ? title : titled(doc)
  const entry = (t: TextEntry, role: Entry['role'], place = t.id): Entry => ({ place, shownAt: t.place, title: (role === 'editor' ? full : title)(t), text: t.text, role })
  return [
    ...texts.map((t) => entry(t, 'viewer')), ...(shown === doc ? [] : [...everyEntry(doc, pages)].filter((t) => wordsIn(t.text) !== '' && known.get(t.id) !== t.text).map((t) => entry(t, 'editor', `${t.id}/all`))),
    ...shown.margin.comments.map((c): Entry => ({ place: c.id, shownAt: shown.addressOf(c.at) ?? '', title: 'Comment', text: [c.text, ...c.replies.map((r) => r.text)].join(' | '), role: 'commenter' })),
  ].flatMap(inParts)
}
