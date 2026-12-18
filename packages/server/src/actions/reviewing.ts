import { isRefusal, refuse, type Refusal, type StoredEdit } from '@office/core'
import { needs } from '../access/roles.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import type { Item } from '../artifacts/merged-parts.ts'
import { tryMerge } from '../artifacts/merging.ts'
import { draft, type DraftRow } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { reviewItem, type Decided, type ReviewItem } from '../store/review-item.ts'
import { draftLinks } from './draft-links.ts'
import type { Call } from './handler.ts'

export interface Part { readonly main: Opened; readonly branch: Opened }
interface InFile extends Item { readonly file: string }
export interface Compared { readonly open: number; readonly going: ReadonlyMap<string, readonly StoredEdit[]>; readonly decided: ReadonlyMap<string, readonly Decided[]>; readonly toReview: () => Promise<Refusal | undefined> }

export async function partsOf(work: Work, its: DraftRow): Promise<readonly Part[] | Refusal> {
  const parts: Part[] = [], files = (await work.tx.all(draftFile.of, { draft: its.id })).map((f) => f.artifact_id)
  work.needed(files.flatMap((artifact) => ['main', its.id].map((branch) => ({ artifact, branch, how: 'save' as const }))))
  for (const id of files) {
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
const decisionIn = (its: ReviewItem | undefined): readonly Decided[] => (its === undefined || its.choice === null || its.decided_by === null ? [] : [{ place: its.shown_at, choice: its.choice, choices: its.shown.choices, person: its.decided_by, ...(its.by_agent === null ? {} : { agent: its.by_agent }) }])
async function review(work: Work, its: DraftRow, items: readonly InFile[]): Promise<void> {
  await work.tx.tell(reviewItem.remove, { draft: its.id, keep: items.map((i) => i.id) })
  for (const i of items) await work.tx.tell(reviewItem.put, { id: i.id, draft: its.id, artifact: i.file, place: i.place, shownAt: i.shownAt, why: i.why, shown: JSON.stringify(i.sides), based: i.based })
  await work.tx.tell(draft.put, { id: its.id, state: 'review' })
}
export async function compared(work: Work, call: Call, its: DraftRow, parts: readonly Part[]): Promise<Compared> {
  const kept = await work.tx.all(reviewItem.of, { draft: its.id }), items: InFile[] = [], going = new Map<string, readonly StoredEdit[]>(), decided = new Map<string, readonly Decided[]>()
  for (const { main, branch } of parts) {
    const found = await tryMerge(work, main, branch, choicesOf(kept, main.row.id), (relied) => call.desk.looks.changed(work, relied))
    going.set(main.row.id, found.edits)
    decided.set(main.row.id, found.items.flatMap((i) => decisionIn(kept.find((k) => k.id === i.id))))
    items.push(...found.items.map((i) => ({ ...i, file: main.row.id })))
  }
  return {
    open: items.filter((i) => i.choice === undefined).length, going, decided,
    toReview: async () => {
      for (const { main, branch } of parts) { const no = await draftLinks(work, call, main, branch); if (no !== undefined) return no }
      await review(work, its, items)
      return undefined
    },
  }
}
