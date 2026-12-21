import { isRefusal, refuse } from '@office/core'
import { child, elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import { found, type Invalid } from './targets.ts'
import { namesOfMoves } from './tracked-moves.ts'
import { changesIn, kindOfChange, textOfChange, type ChangeKind } from './tracked.ts'
import { idOf } from './tree.ts'

export interface ChangeThere { readonly number: number; readonly element: Element; readonly kind: ChangeKind; readonly by: string; readonly when: string; readonly block: BlockId; readonly text: string; readonly move: string | undefined }
export function trackedChanges(doc: DocReader): readonly ChangeThere[] {
  const out: ChangeThere[] = [], formatted = new Map<BlockId, Map<Element, string>>()
  const words = (change: Element, block: BlockId): string => {
    if (change.name !== 'w:rPrChange') return textOfChange(change)
    const known = formatted.get(block)
    if (known !== undefined) return known.get(change) ?? ''
    const p = doc.find(block)
    if (p?.name !== 'w:p') return ''
    const runs = new Map<Element, string>()
    for (const piece of doc.inline(p).pieces) {
      if (piece.deleted !== undefined) continue
      const revision = child(child(piece.run, 'w:rPr'), 'w:rPrChange')
      if (revision !== undefined) runs.set(revision, (runs.get(revision) ?? '') + piece.text)
    }
    formatted.set(block, runs)
    return runs.get(change) ?? ''
  }
  const inside = (e: Element, block: BlockId): void => {
    for (const c of elementsOf(e)) {
      const own = idOf(c) ?? block, kind = kindOfChange(c)
      if (kind !== undefined) out.push({ number: out.length + 1, element: c, kind, by: c.attributes['w:author'] ?? '', when: c.attributes['w:date'] ?? '', block: own, text: words(c, own), move: undefined })
      if (kind !== 'format') inside(c, own)
    }
  }
  for (const story of doc.stories) inside(story.container, story.id)
  if (!out.some((c) => c.kind === 'move-from' || c.kind === 'move-to')) return out
  const names = new Map(doc.stories.flatMap((story) => [...namesOfMoves(story.container)]))
  return out.map((c) => ({ ...c, move: names.get(c.element) }))
}
export function changeSaid(doc: DocReader, all: readonly ChangeThere[], said: string): readonly ChangeThere[] | Invalid {
  const counted = /^change\s+(\d+)$/i.exec(said.trim())
  if (counted !== null) { const one = all[Number(counted[1]) - 1]; return one === undefined ? refuse('invalid', `There is no ${said}. There are ${all.length}`) : [one] }
  const at = found(doc, said)
  if (isRefusal(at)) return at
  const inside = new Set(changesIn(at.element))
  return all.filter((c) => inside.has(c.element) || c.element === at.element)
}
