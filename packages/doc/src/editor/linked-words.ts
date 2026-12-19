import type { Link } from '@office/draw'
import type { DocReader } from '../model/doc.ts'
import { readBlockId } from '../model/ids.ts'
import { tagOf } from '../model/inline.ts'

export function linkTouched(doc: DocReader, block: string, from: number, to: number): Link | undefined {
  const id = readBlockId(block), p = id === undefined ? undefined : doc.find(id)
  if (p?.name !== 'w:p' || doc.margin.links.length === 0) return undefined
  const ends = new Map<string, { readonly from: number; readonly to: number }>()
  for (const piece of doc.inline(p).pieces) {
    for (const tag of piece.controls.flatMap((c) => tagOf(c) ?? [])) ends.set(tag, { from: ends.get(tag)?.from ?? piece.from, to: piece.to })
  }
  return doc.margin.links.find((link) => { const words = ends.get(`office:${link.id}`); return words !== undefined && from < words.to && to > words.from })
}
