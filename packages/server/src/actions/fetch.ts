import { actions, isRefusal, refuse, type Refusal, type Role } from '@office/core'
import { mayOpenDraft, needs, notThere } from '../access/roles.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { fileOf } from '../artifacts/marks.ts'
import { paperOf } from '../artifacts/paper.ts'
import { asOfToday } from '../artifacts/save.ts'
import type { PlacedLink, ReadKind, ReadPart, Trace } from '../artifacts/served-type.ts'
import { approval } from '../store/approval.ts'
import { draft } from '../store/draft.ts'
import { reviewItem } from '../store/review-item.ts'
import { person } from '../store/person.ts'
import { snapshot } from '../store/snapshot.ts'
import { sourceFile } from '../store/source-file.ts'
import { link } from '../store/link.ts'
import type { Marks } from '../store/look.ts'
import { artifact } from '../store/artifact.ts'
import { addressToApprove } from './address.ts'
import { authorOf } from './edit.ts'
import { editListing } from './edit-listing.ts'
import { readFolder } from './folder-reading.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'
import { history, type Paged } from './past.ts'
import { marksOf } from './showing.ts'

const heavy = 500_000
interface Found { readonly revision: number; readonly body: Answer['body']; readonly marks?: Marks }
interface Input extends Paged { readonly id: string; readonly what: 'outline' | 'content' | 'picture' | 'comments' | 'history' | 'comparison' | 'trace' | 'edits' | 'items' | 'draft' | 'approval'; readonly place?: string | undefined; readonly draft?: string | undefined; readonly revision?: number | undefined; readonly since?: number | undefined }

async function branchOf(work: Work, input: Input): Promise<string | Refusal> {
  if (input.draft === undefined) return 'main'
  const main = await work.about(input.id), its = await work.tx.one(draft.one, { id: input.draft })
  return isRefusal(main) ? main : mayOpenDraft(its, main) ?? input.draft
}
const oldEnough = (about: About, revision: number): Refusal | undefined =>
  needs(about.role, 'editor') ?? (revision > now(about) || revision < 0 ? refuse('invalid', `The file is at version ${now(about)}`) : about.draft !== undefined && revision !== now(about) ? refuse('unsupported', 'Only the latest version of a draft can be read') : undefined)
const now = ({ row, draft: its }: About): number => its?.revision ?? row.revision
async function comparison(work: Work, about: About, input: Input): Promise<Found | Refusal> {
  const { draft: its } = about, from = its === undefined ? input.since : its.began_at, to = input.revision ?? now(about)
  if (from === undefined) return needs(about.role, 'editor') ?? refuse('invalid', 'Name the older version in "since"')
  const no = oldEnough(about, to) ?? (its === undefined ? oldEnough(about, from) : undefined)
  if (no !== undefined) return no
  const compared = await work.apart('compare', '', async () => ({ takes: { before: await paperOf(work, { ...about, draft: undefined }, from), after: await paperOf(work, about, to) }, revision: to }))
  if (isRefusal(compared)) return compared
  const { made: all, revision } = compared, skip = Number(input.after ?? 0)
  return { revision, body: { differences: all.slice(skip, skip + input.limit), ...(all.length > skip + input.limit ? { next: String(skip + input.limit) } : {}) } }
}
async function picture(work: Work, about: About, role: Role, input: Input): Promise<Found | Refusal> {
  const index = Number(input.after ?? 0), wanted = input.revision ?? now(about), no = wanted === now(about) ? undefined : oldEnough(about, wanted)
  if (no !== undefined) return no
  const drawn = await work.apart('picture', role, async () => ({ takes: { of: await paperOf(work, about, wanted), place: input.place, index, role }, revision: wanted }))
  if (isRefusal(drawn)) return drawn
  const { made, revision } = drawn, file = fileOf(about.row.id, about.draft?.draft_id ?? 'main')
  return { revision, body: { title: about.row.title, picture: Buffer.from(made.bytes).toString('base64'), notExact: made.notExact, ...(index + 1 < made.pages ? { next: String(index + 1) } : {}) }, marks: wanted === now(about) ? [{ file, revision, marks: made.marks }] : [] }
}
async function sourceOf(work: Work, from: string): Promise<{ readonly id?: string; readonly from?: string }> {
  const id = /\bup_\w+/.exec(from)?.[0]
  if (id === undefined) return {}
  const its = await work.tx.one(sourceFile.one, { id })
  return its === undefined ? { from: from.replace(id, 'a file that you cannot open') } : { id, from: from.replace(id, `"${its.name}"`) }
}
async function sources(work: Work, id: string, all: readonly PlacedLink[], steps: readonly Trace[], place: string | undefined): Promise<readonly unknown[]> {
  const rows = new Map((await work.tx.all(link.into, { artifact: id })).map((l) => [l.link_id, l])), links = new Map(all.map((l) => [l.id, l])), out: unknown[] = []
  const linked = async (l: PlacedLink, depth: number | undefined): Promise<unknown> => {
    const its = await work.tx.one(artifact.one, { id: l.artifact }), row = rows.get(l.id), at = { place: l.shownAt, value: l.shown, ...(depth === undefined ? {} : { depth }) }
    if (its === undefined || its.role === null) return { ...at, from: 'Another file that you cannot open', state: 'not_visible_to_you' }
    return { ...at, id: its.id, from: `${l.address} in "${its.title}"`, state: its.gone ? 'gone' : row === undefined ? 'not_checked_yet' : row.state !== 'current' ? row.state : row.checked_to < its.revision ? 'not_checked_yet' : 'current' }
  }
  for (const { link: linkId, ...step } of steps) {
    const its = linkId === undefined ? undefined : links.get(linkId)
    if (its === undefined) out.push({ ...step, ...await sourceOf(work, step.from), state: 'current' }); else { out.push(await linked(its, step.depth)); links.delete(its.id) }
  }
  if (place === undefined) for (const l of links.values()) out.push(await linked(l, undefined))
  return out
}
async function approvalState(work: Work, call: Call, id: string): Promise<Answer | Refusal> {
  const its = await work.tx.one(approval.one, { id })
  return its === undefined ? notThere() : { body: { id, type: 'document', what: 'approval', revision: 0, approval: its.state, ...(its.state === 'waiting' ? { approvalUrl: addressToApprove(call.desk.origin, id) } : {}) } }
}
async function waitingIn(work: Work, opened: About, input: Input): Promise<Answer['body'] | Refusal> {
  if (input.draft === undefined) return refuse('invalid', 'Name the "draft"')
  const its = await work.tx.one(draft.one, { id: input.draft }), no = mayOpenDraft(its, opened)
  if (no !== undefined) return no
  const items = (await work.tx.all(reviewItem.of, { draft: input.draft })).filter((i) => i.artifact_id === input.id)
  return { title: opened.row.title, clashes: items.map((i) => ({ ...i.shown, item: i.id, place: i.shown_at, why: i.why, ...(i.choice === null ? {} : { choice: i.choice }), ...(i.suggestion === null ? {} : { suggests: i.suggestion.choice, suggestsWhy: i.suggestion.why, suggestedBy: i.suggestion.by }) })) }
}
interface Reading { readonly part: ReadPart; readonly links: readonly PlacedLink[]; readonly revision: number; readonly marks: Marks }
async function reading(work: Work, about: About, input: Input, what: ReadKind): Promise<Reading | Refusal> {
  const { role, row, draft: its } = about, branch = its?.draft_id ?? 'main', revision = input.revision ?? now(about), isNow = revision === now(about), ask = { what, place: input.place, after: input.after, limit: input.limit, role: role ?? 'viewer' }
  if (isNow && await isLight(work, about)) {
    const opened = work.file(input.id, branch)
    if (isRefusal(opened)) return opened
    const { file } = opened.held, part = file.read(ask)
    return isRefusal(part) ? part : { part, links: what === 'trace' ? file.links() : [], revision: opened.held.revision, marks: marksOf(opened.held, part.marks.keys()) }
  }
  const no = isNow ? undefined : oldEnough(about, revision)
  if (no !== undefined) return no
  const found = await work.apart('read', role ?? '', async () => ({ takes: { of: await paperOf(work, about, revision), ask }, revision }))
  return isRefusal(found) ? found : { ...found.made, revision: found.revision, marks: isNow ? [{ file: fileOf(row.id, branch), revision: found.revision, marks: Object.fromEntries(found.made.part.marks) }] : [] }
}
async function isLight(work: Work, { row, draft: its }: About): Promise<boolean> {
  return work.isOpen(row.id, its?.draft_id ?? 'main') || ((await work.tx.one(snapshot.before, { artifact: row.id, revision: row.revision }))?.size ?? 0) < heavy
}
async function readingOf(work: Work, about: About, input: Input, what: ReadKind): Promise<Found | Refusal> {
  const found = await reading(work, about, input, what)
  if (isRefusal(found)) return found
  const { part: { marks: _, sources: steps, comments, ...part }, links, revision, marks } = found
  return { revision, marks, body: { ...part, ...(comments === undefined ? {} : { comments: await named(work, comments) }), ...(what === 'trace' ? { sources: await sources(work, about.row.id, links, steps ?? [], input.place) } : {}) } }
}
async function found(work: Work, about: About, role: Role, input: Input): Promise<Found | Refusal> {
  const here = (body: Answer['body'] | Refusal): Found | Refusal => (isRefusal(body) ? body : { revision: now(about), body })
  switch (input.what) {
    case 'items': return refuse('invalid', 'This is a file. Only a workspace or a folder has items')
    case 'approval': return refuse('invalid', 'Name the ID of the approval')
    case 'draft': return here(await waitingIn(work, about, input))
    case 'edits': return here(editListing(about.type, input.place))
    case 'history': return here(needs(role, 'editor') ?? await history(work, about, input))
    case 'comparison': return comparison(work, about, input)
    case 'picture': return picture(work, about, role, input)
    case 'comments': return needs(role, 'commenter') ?? readingOf(work, about, input, input.what)
    case 'content': case 'outline': case 'trace': return readingOf(work, about, input, input.what)
  }
}
const readsNow: ReadonlySet<Input['what']> = new Set<Input['what']>(['content', 'outline', 'comments', 'trace'])
export const fetch = (): Carried => carry(actions.fetch, {
  wants: (input: Input, isOpen) => (input.revision === undefined && readsNow.has(input.what) && isOpen(input.id, input.draft ?? 'main') ? [{ artifact: input.id, branch: input.draft ?? 'main', how: 'look' as const }] : []),
  run: async (work, call, input: Input) => {
    if (input.id.startsWith('p_')) return approvalState(work, call, input.id)
    if (input.id.startsWith('w_') || input.id.startsWith('f_')) return readFolder(work, call, input)
    const branch = await branchOf(work, input)
    if (isRefusal(branch)) return branch
    const about = await (input.revision === undefined ? asOfToday(work, input.id, branch, authorOf(call)) : work.about(input.id, branch))
    if (isRefusal(about)) return about
    const { role, row } = about
    if (role === undefined || (row.gone && role !== 'owner')) return notThere()
    const answer = await found(work, about, role, input)
    return isRefusal(answer) ? answer : { body: { id: row.id, type: row.type, what: input.what, title: row.title, revision: answer.revision, ...answer.body }, marks: answer.marks ?? [] }
  },
})
async function named(work: Work, comments: NonNullable<ReadPart['comments']>): Promise<ReadPart['comments']> {
  const names = new Map((await work.tx.all(person.some, { ids: [...new Set(comments.map((c) => c.by))] })).map((p) => [p.id, p.name]))
  return comments.map((c) => ({ ...c, by: names.get(c.by) ?? c.by }))
}
