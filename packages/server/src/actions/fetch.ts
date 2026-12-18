import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { needs, notThere } from '../access/roles.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { freshen } from '../artifacts/save.ts'
import type { ReadPart } from '../artifacts/served-type.ts'
import { approval } from '../store/approval.ts'
import { draft } from '../store/draft.ts'
import { reviewItem } from '../store/review-item.ts'
import { person } from '../store/person.ts'
import { link } from '../store/link.ts'
import { artifact } from '../store/artifact.ts'
import { addressToApprove, addressToReview } from './address.ts'
import { authorOf, mayOpenDraft } from './edit.ts'
import { editListing } from './edit-listing.ts'
import { readFolder } from './folder-reading.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'
import { history, type Paged } from './past.ts'
import { marksOf } from './showing.ts'

interface Input extends Paged { readonly id: string; readonly what: 'outline' | 'content' | 'picture' | 'comments' | 'history' | 'comparison' | 'trace' | 'edits' | 'items' | 'draft' | 'approval'; readonly place?: string | undefined; readonly draft?: string | undefined; readonly revision?: number | undefined; readonly since?: number | undefined }

async function branchOf(work: Work, input: Input): Promise<string | Refusal> {
  if (input.draft === undefined) return 'main'
  const main = work.file(input.id), its = await work.tx.one(draft.one, { id: input.draft })
  return isRefusal(main) ? main : mayOpenDraft(its, main) ?? input.draft
}
const older = async (work: Work, opened: Opened, revision: number | undefined): Promise<Opened['held'] | Refusal> => {
  if (revision === undefined || revision === opened.held.revision) return opened.held
  return needs(opened.role, 'editor') ?? (revision > opened.held.revision || revision < 0 ? refuse('invalid', `The file is at version ${opened.held.revision}`) : opened.draft === undefined ? work.version(opened, revision) : refuse('unsupported', 'Only the latest version of a draft can be read'))
}
async function comparison(work: Work, opened: Opened, input: Input): Promise<Answer['body'] | Refusal> {
  const no = needs(opened.role, 'editor'), from = input.since
  if (no !== undefined) return no
  const after = await older(work, opened, input.revision), before = opened.draft !== undefined ? (await work.version(opened, opened.draft.began_at)) : from === undefined ? refuse('invalid', 'Name the older version in "since"') : await older(work, opened, from)
  if (isRefusal(after)) return after
  if (isRefusal(before)) return before
  const all = before.file.differences(after.file.save()), skip = Number(input.after ?? 0)
  return { differences: all.slice(skip, skip + input.limit), ...(all.length > skip + input.limit ? { next: String(skip + input.limit) } : {}) }
}
async function picture(opened: Opened, held: Opened['held'], call: Call, input: Input): Promise<Answer['body'] | Refusal> {
  const pages = held.file.pages(input.place), { painter } = call.desk
  if (isRefusal(pages)) return pages
  if (painter === undefined) return refuse('unsupported', 'This server cannot make pictures yet. Read the content instead')
  const index = Number(input.after ?? 0), made = await painter.picture(pages, index)
  return isRefusal(made) ? made : { title: opened.row.title, picture: Buffer.from(made.bytes).toString('base64'), notExact: made.notExact, ...(index + 1 < pages.count ? { next: String(index + 1) } : {}) }
}
async function sources(work: Work, opened: Opened, found: ReadPart['sources']): Promise<readonly unknown[]> {
  const rows = new Map((await work.tx.all(link.into, { artifact: opened.row.id })).map((l) => [l.place, l])), out: unknown[] = (found ?? []).map((s) => ({ ...s, state: 'current' }))
  for (const l of opened.held.file.links()) {
    const its = await work.tx.one(artifact.one, { id: l.artifact }), row = rows.get(l.place)
    if (its === undefined || its.role === null) { out.push({ place: l.shownAt, from: 'Another file that you cannot open', state: 'not_visible_to_you', value: l.shown }); continue }
    out.push({ place: l.shownAt, id: its.id, from: `${l.address} in "${its.title}"`, value: l.shown, state: its.gone ? 'gone' : row === undefined ? 'not_checked_yet' : row.state !== 'current' ? row.state : row.checked_to < its.revision ? 'not_checked_yet' : 'current' })
  }
  return out
}
async function approvalState(work: Work, call: Call, id: string): Promise<Answer | Refusal> {
  const its = await work.tx.one(approval.one, { id })
  return its === undefined ? notThere() : { body: { id, type: 'document', what: 'approval', revision: 0, approval: its.state, ...(its.state === 'waiting' ? { approvalUrl: addressToApprove(call.desk.origin, id) } : {}) } }
}
async function waitingIn(work: Work, call: Call, opened: Opened, input: Input): Promise<Answer['body'] | Refusal> {
  if (input.draft === undefined) return refuse('invalid', 'Name the "draft"')
  const its = await work.tx.one(draft.one, { id: input.draft }), no = mayOpenDraft(its, opened)
  if (no !== undefined) return no
  const items = (await work.tx.all(reviewItem.of, { draft: input.draft })).filter((i) => i.artifact_id === input.id)
  return { title: addressToReview(call.desk.origin, input.id, input.draft), clashes: items.map((i) => ({ item: i.id, place: i.shown_at, why: i.why, ...(i.choice === null ? {} : { choice: i.choice }) })) }
}
export const fetch = (): Carried => carry(actions.fetch, {
  wants: (input: Input) => (input.id.startsWith('a_') ? [{ artifact: input.id, branch: 'main', how: 'look' as const }] : []),
  run: async (work, call, input) => {
    if (input.id.startsWith('p_')) return approvalState(work, call, input.id)
    if (input.id.startsWith('w_') || input.id.startsWith('f_')) return readFolder(work, call, input)
    const branch = await branchOf(work, input)
    if (isRefusal(branch)) return branch
    const opened = work.file(input.id, branch)
    if (isRefusal(opened)) return opened
    const { role, row, type } = opened
    if (role === undefined) return notThere()
    if (row.gone && role !== 'owner') return notThere()
    if (input.revision === undefined) await freshen(work, opened, authorOf(call))
    const held = await older(work, opened, input.what === 'comparison' ? undefined : input.revision)
    if (isRefusal(held)) return held
    const common = { id: row.id, type: row.type, what: input.what, title: row.title, revision: held.revision }, current = held === opened.held
    const answer = (body: Answer['body'] | Refusal): Answer | Refusal => (isRefusal(body) ? body : { body: { ...common, ...body } })
    switch (input.what) {
      case 'items': return refuse('invalid', 'This is a file. Only a workspace or a folder has items')
      case 'approval': return refuse('invalid', 'Name the ID of the approval')
      case 'draft': return answer(await waitingIn(work, call, opened, input))
      case 'edits': return answer(editListing(type, input.place))
      case 'history': return answer(needs(role, 'editor') ?? await history(work, opened, input))
      case 'comparison': return answer(await comparison(work, opened, input))
      case 'picture': { const body = await picture(opened, held, call, input); return isRefusal(body) ? body : { body: { ...common, ...body }, marks: current ? marksOf(held, [...(contentMarks(held, input, role))]) : [] } }
      case 'comments': { const no = needs(role, 'commenter'); if (no !== undefined) return no; break }
      case 'content': case 'outline': case 'trace': break
    }
    const read = held.file.read({ what: input.what, place: input.place, after: input.after, limit: input.limit, role })
    if (isRefusal(read)) return read
    const { marks, sources: found, comments, ...part } = read
    return { body: { ...common, ...part, ...(comments === undefined ? {} : { comments: await named(work, comments) }), ...(input.what === 'trace' ? { sources: await sources(work, opened, found) } : {}) }, marks: current ? marksOf(held, marks.keys()) : [] }
  },
})
async function named(work: Work, comments: NonNullable<ReadPart['comments']>): Promise<ReadPart['comments']> {
  const names = new Map((await work.tx.all(person.some, { ids: [...new Set(comments.map((c) => c.by))] })).map((p) => [p.id, p.name]))
  return comments.map((c) => ({ ...c, by: names.get(c.by) ?? c.by }))
}
const contentMarks = (held: Opened['held'], input: Input, role: NonNullable<Opened['role']>) => { const read = held.file.read({ what: 'content', place: input.place, after: undefined, limit: 500, role }); return isRefusal(read) ? [] : read.marks.keys() }
