import type { Link } from '@office/draw'
import type { SeenLink, Words } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { linkedStretch } from '../model/file-order.ts'
import { readBlockId } from '../model/ids.ts'
import { tagOf } from '../model/inline.ts'

export function lostWords(doc: DocReader, links: readonly SeenLink[], block: string): readonly Words[] {
  const gone = links.filter((l) => l.state === 'gone'), id = gone.length === 0 ? undefined : readBlockId(block), p = id === undefined ? undefined : doc.find(id)
  return p?.name !== 'w:p' ? [] : gone.flatMap((l) => linkedStretch(doc, p, l.id) ?? [])
}
export function linkTouched(doc: DocReader, block: string, from: number, to: number): Link | undefined {
  const id = readBlockId(block), p = id === undefined ? undefined : doc.find(id)
  if (p?.name !== 'w:p' || doc.margin.links.length === 0) return undefined
  const ends = new Map<string, { readonly from: number; readonly to: number }>()
  for (const piece of doc.inline(p).pieces) {
    for (const tag of piece.controls.flatMap((c) => tagOf(c) ?? [])) ends.set(tag, { from: ends.get(tag)?.from ?? piece.from, to: piece.to })
  }
  return doc.margin.links.find((link) => { const words = ends.get(`office:${link.id}`); return words !== undefined && from < words.to && to > words.from })
}
