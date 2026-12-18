import { isRefusal, refuse, type Refusal } from '@office/core'
import { mayOpenDraft, notThere } from '../access/roles.ts'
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
  return {
    title: opened.row.title, draft: id, draftState: its.state, ...part(call, its.state, handed), ...(handed === undefined ? {} : { handedOver: { by: handed.by, at: handed.at } }), ...(alsoIn.length === 0 ? {} : { alsoIn }),
    clashes: items.map((i) => ({ ...i.shown, item: i.id, place: i.shown_at, why: i.why, ...decision(i, names), ...(i.suggestion === null ? {} : { suggests: i.suggestion.choice, suggestsWhy: i.suggestion.why, suggestedBy: i.suggestion.by }) })),
  }
}
