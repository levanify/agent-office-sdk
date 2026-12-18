import type { DocReader } from '../model/doc.ts'
import { headingsOf } from '../model/headings.ts'
import type { Beside } from './raw-edits.ts'

export function sectionBlocks(doc: DocReader, block: string, by: 1 | -1): { readonly blocks: readonly string[]; readonly where: Beside } | undefined {
  const all = headingsOf(doc), at = all.findIndex((h) => h.block === block), own = all[at]
  if (own === undefined) return undefined
  const seat = (id: typeof own.block | undefined): number => (id === undefined ? doc.blocks.length : doc.blockAt(id) ?? doc.blocks.length), end = (i: number, level: number): number => seat(all.slice(i + 1).find((h) => h.level <= level)?.block), from = seat(own.block), to = end(at, own.level), blocks = doc.blocks.slice(from, to).map((b) => b.id)
  if (by > 0) { const next = all.findIndex((h) => seat(h.block) === to), after = next < 0 || (all[next]?.level ?? 0) < own.level ? undefined : doc.blocks[end(next, own.level) - 1]?.id; return after === undefined ? undefined : { blocks, where: { after } } }
  const before = all.slice(0, at).findLast((h) => h.level <= own.level)
  return before === undefined || before.level < own.level ? undefined : { blocks, where: { before: before.block } }
}
