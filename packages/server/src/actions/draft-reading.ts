import { isRefusal, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { mayOpenDraft, notThere } from '../access/roles.ts'
import type { Elsewhere } from '../artifacts/merged-parts.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { person } from '../store/person.ts'
import { reviewItem, type ReviewItem } from '../store/review-item.ts'
import type { Answer, Call } from './handler.ts'
import { handoverOf, type Handover } from './handing-over.ts'
import { decisionBy } from './past.ts'

function decision({ choice, decided_by: who, by_agent: agent }: ReviewItem, names: ReadonlyMap<string, string>): object {
  if (choice === null) return {}
  if (who === null) return { choice }
  const { by, via, why, handedOverBy } = decisionBy({ person: who, agent: agent ?? undefined }, names)
  return { choice, decidedBy: by, decidedVia: via, ...(why === undefined ? {} : { decidedWhy: why, handedOverBy }) }
}
async function openTo(work: Work, files: readonly string[]): Promise<ReadonlySet<string>> {
  const all = await Promise.all([...new Set(files)].map(async (file) => ({ file, about: await work.about(file) })))
  return new Set(all.flatMap(({ file, about }) => (isRefusal(about) || about.role === undefined ? [] : [file])))
}
const placesIn = ({ shown }: ReviewItem): readonly Elsewhere[] => z.object({ elsewhere: z.array(z.object({ file: z.string(), shownAt: z.string() })).default([]) }).parse(shown).elsewhere
function shownTo(item: ReviewItem, open: ReadonlySet<string>): object {
  const { elsewhere: _all, main, ...rest } = item.shown, all = placesIn(item), [first] = all, seen = all.filter((p) => open.has(p.file))
  const place = all.length === 0 || seen.length < all.length ? item.shown_at : all.length === 1 && first !== undefined ? first.shownAt : `${item.shown_at} (${seen.slice(0, 8).map((p) => p.shownAt).join(', ')})`
  return { ...rest, ...(main === undefined || seen.length < all.length ? {} : { main }), place }
}
const part = ({ who }: Call, state: string, handed: Handover | undefined): object => (state !== 'review' || who.only_reads ? {} : { youMay: who.kind === 'web' || handed !== undefined ? 'decide' : 'suggest' })
export async function readDraft(work: Work, call: Call, opened: About, id: string | undefined): Promise<Answer['body'] | Refusal> {
  if (id === undefined) return refuse('invalid', 'Name the "draft"')
  const its = await work.tx.one(draft.one, { id }), no = mayOpenDraft(its, opened), file = opened.row.id
  if (no !== undefined || its === undefined) return no ?? notThere()
  const all = await work.tx.all(reviewItem.of, { draft: id }), handed = await handoverOf(work, its), items = all.filter((i) => i.artifact_id === file), alsoIn: object[] = []
  const names = new Map((await work.tx.all(person.some, { ids: [...new Set(items.flatMap((i) => [i.decided_by ?? [], i.by_agent?.handedBy ?? []].flat()))] })).map((p) => [p.id, p.name]))
  for (const { artifact_id: other } of await work.tx.all(draftFile.of, { draft: id })) {
    const open = all.filter((i) => i.artifact_id === other && i.choice === null).length, about = other === file || open === 0 ? undefined : await work.about(other)
    if (about !== undefined && !isRefusal(about) && mayOpenDraft(its, about) === undefined) alsoIn.push({ id: other, title: about.row.title, open })
  }
  const open = await openTo(work, items.flatMap((i) => placesIn(i).map((p) => p.file)))
  return {
    title: opened.row.title, draft: id, draftState: its.state, fileRevision: opened.row.revision, ...part(call, its.state, handed), ...(handed === undefined ? {} : { handedOver: { by: handed.by, at: handed.at } }), ...(alsoIn.length === 0 ? {} : { alsoIn }),
    clashes: items.map((i) => ({ ...shownTo(i, open), item: i.id, why: i.why, ...decision(i, names), ...(i.suggestion === null ? {} : { suggests: i.suggestion.choice, suggestsWhy: i.suggestion.why, suggestedBy: i.suggestion.by }) })),
  }
}
