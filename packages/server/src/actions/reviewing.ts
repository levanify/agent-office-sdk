import { isRefusal, refuse, type Refusal, type StoredEdit } from '@office/core'
import { needs } from '../access/roles.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { tryMerge, type Item } from '../artifacts/merging.ts'
import { draft, type DraftRow } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { reviewItem, type ReviewItem } from '../store/review-item.ts'
import { freshId } from '../store/together/transaction.ts'
import { draftLinks } from './draft-links.ts'
import type { Call } from './handler.ts'

export interface Part { readonly main: Opened; readonly branch: Opened }
interface InFile extends Item { readonly file: string }
export interface Compared { readonly open: number; readonly going: ReadonlyMap<string, readonly StoredEdit[]>; readonly toReview: () => Promise<Refusal | undefined> }

export async function partsOf(work: Work, its: DraftRow): Promise<readonly Part[] | Refusal> {
  const parts: Part[] = []
  for (const { artifact_id: id } of await work.tx.all(draftFile.of, { draft: its.id })) {
    const main = work.file(id, 'main', 'save'), branch = work.file(id, its.id, 'save')
    if (isRefusal(main)) return refuse('not_allowed', 'This draft also changes another file that you cannot open')
    if (isRefusal(branch)) return branch
    const no = needs(main.role, 'editor')
    if (no !== undefined) return no
    if (main.row.gone) return refuse('deleted', `"${main.row.title}" is in the bin`)
    await work.reach(main.held, branch.draft?.began_at ?? 0)
    await work.reach(branch.held, 0)
    parts.push({ main, branch })
  }
  const needsFirst = new Map(parts.map((p) => [p.main.row.id, new Set(p.branch.held.file.links().map((l) => String(l.artifact)))])), out: Part[] = []
  while (out.length < parts.length) {
    const next = parts.find((p) => !out.includes(p) && parts.every((q) => q === p || out.includes(q) || needsFirst.get(p.main.row.id)?.has(q.main.row.id) !== true))
    if (next === undefined) return refuse('unsupported', `These files show each other's numbers in a circle: ${parts.filter((p) => !out.includes(p)).map((p) => p.main.row.title).join(', ')}`)
    out.push(next)
  }
  return out
}
const choicesOf = (kept: readonly ReviewItem[], file: string): ReadonlyMap<string, ReviewItem> => new Map(kept.filter((k) => k.artifact_id === file).map((k) => [k.place, k]))
async function review(work: Work, its: DraftRow, items: readonly InFile[], kept: readonly ReviewItem[]): Promise<void> {
  const keep: string[] = []
  for (const i of items) {
    const id = kept.find((k) => k.artifact_id === i.file && k.place === i.place)?.id ?? freshId('i')
    keep.push(id)
    await work.tx.tell(reviewItem.put, { id, draft: its.id, artifact: i.file, place: i.place, shownAt: i.shownAt, why: i.why, shown: JSON.stringify(i.sides), based: i.based })
  }
  await work.tx.tell(reviewItem.remove, { draft: its.id, keep })
  await work.tx.tell(draft.put, { id: its.id, state: 'review' })
}
export async function compared(work: Work, call: Call, its: DraftRow, parts: readonly Part[]): Promise<Compared> {
  const kept = await work.tx.all(reviewItem.of, { draft: its.id }), items: InFile[] = [], going = new Map<string, readonly StoredEdit[]>()
  for (const { main, branch } of parts) {
    const found = await tryMerge(work, main, branch, choicesOf(kept, main.row.id), (relied) => call.desk.looks.changed(work, relied, 50))
    going.set(main.row.id, found.edits)
    items.push(...found.items.map((i) => ({ ...i, file: main.row.id })))
  }
  return {
    open: items.filter((i) => i.choice === undefined).length, going,
    toReview: async () => {
      for (const { main, branch } of parts) { const no = await draftLinks(work, call, main, branch); if (no !== undefined) return no }
      await review(work, its, items, kept)
      return undefined
    },
  }
}
