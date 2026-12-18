import { captionIn } from '../model/captions.ts'
import { picturesOf } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { headingsOf } from '../model/headings.ts'
import { trackedChanges } from '../model/change-list.ts'
import { withoutSource } from '../read/unsourced.ts'
import type { UserText } from '@office/core'
import type { SeenLink } from '@office/draw/editor'
import { pictureFacts } from './pictures-on-page.ts'

export interface CheckPlace { readonly at: string; readonly title: string; readonly says: string }
export interface CheckList { readonly title: string; readonly says: string; readonly places: readonly CheckPlace[] }
export function checksOf(doc: DocReader, linked: readonly SeenLink[], addressOf: (at: UserText) => string | undefined): readonly CheckList[] {
  const name = (at: UserText): string => addressOf(at) ?? 'Its place is gone', headings = headingsOf(doc)
  const links = linked.filter((l) => l.state !== 'current').map((l) => ({ at: l.at, title: name(l.at), says: l.state === 'changed' ? 'The number has changed in its spreadsheet' : l.state === 'gone' ? 'Its spreadsheet is gone' : l.state === 'not_visible_to_you' ? 'You cannot open its spreadsheet' : 'Not checked yet' }))
  const jumps = headings.flatMap((h, i) => { const before = headings[i - 1]?.level ?? -1; return h.level > before + 1 ? [{ at: h.block, title: h.text, says: before < 0 ? `The first heading has level ${h.level + 1}` : `From level ${before + 1} to level ${h.level + 1}` }] : [] })
  const pictures = picturesOf(doc).flatMap((p, i) => { const facts = pictureFacts(doc, `${p.block}/d${p.number}`); return facts === undefined || facts.description.trim() !== '' ? [] : [{ at: p.block, title: p.chart ? `Chart ${i + 1}` : `Picture ${i + 1}`, says: 'Say what it shows, for people who cannot see it' }] })
  const captions = doc.blocks.flatMap((b, i) => { const beside = [doc.blocks[i - 1], doc.blocks[i + 1]]; return b.kind !== 'table' || beside.some((x) => x?.kind === 'paragraph' && captionIn(doc, x.id, x.element) !== undefined) ? [] : [{ at: String(b.id), title: `Table ${b.number}`, says: 'It has no caption' }] })
  const sources = withoutSource(doc).map((n) => ({ at: n.at, title: name(n.at), says: n.numbers.slice(0, 6).join(', ') })), changes = trackedChanges(doc).map((c) => ({ at: String(c.block), title: `Change ${c.number}`, says: c.by }))
  return [
    { title: 'Linked numbers to look at', says: 'These may not be the numbers that the spreadsheet has now', places: links }, { title: 'Tracked changes', says: 'Accept or refuse them before you send the document', places: changes }, { title: 'Headings that skip a level', says: 'The outline and the table of contents look odd with them', places: jumps },
    { title: 'Pictures without a description', says: 'A screen reader has nothing to say for them', places: pictures }, { title: 'Tables without a caption', says: 'Nobody can refer to them by number', places: captions }, { title: 'Numbers without a source', says: 'Link them to a spreadsheet, or say where they come from', places: sources },
  ]
}
