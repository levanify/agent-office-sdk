import type { Presenting } from './session.ts'
import { actions, isRefusal, refuse, type CellFind, type FilterView, type DuplicateKeys, type SplitFields, type Refusal, type Role } from '@office/core'
import type { SourceKind, TraceStep } from '@office/draw'
import { needs, notThere } from '../access/roles.ts'
import type { About, Apart, Work } from '../artifacts/keeper.ts'
import { fileOf } from '../artifacts/marks.ts'
import { lostIn, shownPaper, type Into } from '../artifacts/link-states.ts'
import { paperOf } from '../artifacts/paper.ts'
import { asOfToday } from '../artifacts/save.ts'
import { dependentsSaid, everyDependent, linkedNumbers, notCurrentLinks, type LinkedNumber } from '../artifacts/linked-numbers.ts'
import { typedBy, type Typed } from '../artifacts/who-typed.ts'
import type { PlacedLink, ReadKind, ReadPart } from '../artifacts/served-type.ts'
import { approval } from '../store/approval.ts'
import { freshKey } from '../store/together/transaction.ts'
import { person } from '../store/person.ts'
import { snapshot } from '../store/snapshot.ts'
import { sourceFor } from '../artifacts/source-files.ts'
import type { Marks } from '../store/look.ts'
import { addressedBy, addressToApprove } from './address.ts'
import { readDraft } from './draft-reading.ts'
import { authorOf } from './edit.ts'
import { editListing, operationsOf } from './edit-listing.ts'
import { readFolder } from './folder-reading.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'
import { history, type Paged } from './past.ts'
import { marksOf } from './showing.ts'
import { branchOf } from './which-draft.ts'

const heavy = 500_000, mostStale = 40
interface Found { readonly revision: number; readonly body: Answer['body']; readonly marks?: Marks; readonly isOnlyALook?: true }
interface Input extends Paged { readonly id: string; readonly what: 'outline' | 'content' | 'object' | 'picture' | 'view' | 'comments' | 'history' | 'comparison' | 'trace' | 'dependents' | 'edits' | 'capabilities' | 'presentation' | 'items' | 'draft' | 'approval'; readonly place?: string | undefined; readonly places?: readonly string[] | undefined; readonly filterView?: FilterView | undefined; readonly duplicates?: DuplicateKeys | undefined; readonly split?: SplitFields | undefined; readonly find?: CellFind | undefined; readonly only?: SourceKind | undefined; readonly draft?: string | undefined; readonly revision?: number | undefined; readonly since?: number | undefined }

const oldEnough = (about: About, revision: number): Refusal | undefined =>
  needs(about.role, 'editor') ?? (revision > now(about) || revision < 0 ? refuse('invalid', `The file is at version ${now(about)}`) : about.draft !== undefined && revision !== now(about) ? refuse('unsupported', 'Only the latest version of a draft can be read') : undefined)
const now = ({ row, draft: its }: About): number => its?.revision ?? row.revision
const intoOf = (about: About, revision = now(about)): Into => ({ id: about.row.id, draft: about.draft?.draft_id, older: revision < now(about) ? revision : undefined })
async function comparison(work: Work, about: About, input: Input): Promise<Found | Refusal> {
  const { draft: its } = about, from = its === undefined ? input.since : its.began_at, to = input.revision ?? now(about)
  if (from === undefined) return needs(about.role, 'editor') ?? refuse('invalid', 'Name the older version in "since"')
  const no = oldEnough(about, to) ?? (its === undefined ? oldEnough(about, from) : undefined)
  if (no !== undefined) return no
  const compared = await work.apart('compare', '', async () => ({ takes: { before: await paperOf(work, { ...about, draft: undefined }, from), after: await paperOf(work, about, to) }, revision: to }))
  if (isRefusal(compared)) return compared
  const { made: all, revision } = compared, skip = Number(input.after ?? 0)
  return { revision, body: { differenceCount: all.length, differences: all.slice(skip, skip + input.limit), ...(all.length > skip + input.limit ? { next: String(skip + input.limit) } : {}) } }
}
async function picture(work: Work, call: Call, about: About, role: Role, input: Input): Promise<Found | Refusal> {
  const index = Number(input.after ?? 0), wanted = input.revision ?? now(about), no = wanted === now(about) ? undefined : oldEnough(about, wanted)
  if (no !== undefined) return no
  if (input.places !== undefined && input.place !== undefined) return refuse('invalid', 'Name one place in "place", or several in "places"')
  const all: (Apart<'picture'> & { readonly place: string | undefined })[] = []
  for (const place of input.places ?? [input.place]) {
    const drawn = await work.apart('picture', JSON.stringify([role, place ?? null]), async () => ({ takes: { of: await shownPaper(work, about, wanted), place, index, role }, revision: wanted }))
    if (isRefusal(drawn)) return input.places === undefined ? drawn : refuse(drawn.refused, `${place ?? ''}: ${drawn.message}`)
    all.push({ ...drawn, place })
  }
  const file = fileOf(about.row.id, about.draft?.draft_id ?? 'main'), links = new Map(all.flatMap(({ made }) => made.links.map((l) => [l.id, l])))
  return { revision: wanted, body: { title: about.row.title, ...picturesSaid(all, index, input.places !== undefined), ...await staleIn(work, call, intoOf(about, wanted), [...links.values()]) }, marks: wanted === now(about) ? all.map(({ revision, made }) => ({ file, revision, marks: made.marks })) : [] }
}
function picturesSaid(all: readonly (Apart<'picture'> & { readonly place: string | undefined })[], index: number, several: boolean): Answer['body'] {
  const said = all.map(({ made, place }) => ({ place: place ?? '', picture: Buffer.from(made.bytes).toString('base64'), ...(made.notExact.length === 0 ? {} : { notExact: made.notExact }), more: made.pages - index - 1 })), [only] = said
  if (several) return { pictures: said.map(({ more, ...one }) => ({ ...one, ...(more < 1 ? {} : { next: String(index + 1) }) })) }
  return only === undefined ? {} : { picture: only.picture, ...(only.notExact === undefined ? {} : { notExact: only.notExact }), ...(only.more < 1 ? {} : { next: String(index + 1) }) }
}
async function view(work: Work, call: Call, about: About, role: Role, { place, since, revision }: Input): Promise<Found | Refusal> {
  const wanted = now(about), mayEdit = !call.who.only_reads && needs(role, 'editor') === undefined
  if (revision !== undefined && revision !== wanted) return refuse('unsupported', 'A view always shows the latest version. Ask for a picture of an older one')
  if (!about.type.capabilities.view) return refuse('unsupported', 'This server cannot show this file in a chat. Read its content instead')
  if (since === wanted) {
    const links = await work.apart('links', JSON.stringify([role, place ?? null]), async () => ({ takes: { of: await paperOf(work, about), shown: { role, place } }, revision: wanted }))
    if (isRefusal(links)) return links
    if (place !== undefined || links.made.length === 0) return { revision: wanted, body: { mayEdit, ...await staleIn(work, call, intoOf(about), links.made) }, isOnlyALook: true }
  }
  const seen = await work.apart('view', JSON.stringify([role, place ?? null]), async () => ({ takes: { of: await shownPaper(work, about, wanted), place, role }, revision: wanted }))
  if (isRefusal(seen)) return seen
  const { made, revision: at } = seen
  return { revision: at, body: { mayEdit, view: made.view, ...await staleIn(work, call, intoOf(about), made.links) }, marks: [{ file: fileOf(about.row.id, about.draft?.draft_id ?? 'main'), revision: at, marks: made.marks }] }
}
async function sourceOf(work: Work, from: string): Promise<{ readonly id?: string; readonly from?: string } | Refusal> {
  const id = /\bup_\w+/.exec(from)?.[0]
  if (id === undefined) return {}
  const its = await sourceFor(work, id)
  if (isRefusal(its)) return its
  return its === undefined ? { from: from.replace(id, 'a file that you cannot open') } : { id, from: from.replace(id, `"${its.name}"`) }
}
async function sources(work: Work, call: Call, about: About, revision: number, all: readonly PlacedLink[], steps: readonly TraceStep[]): Promise<readonly unknown[] | Refusal> {
  const into = intoOf(about, revision), places = steps.flatMap(({ at }) => at ?? []), typed = places.length === 0 || about.role === undefined || needs(about.role, 'editor') !== undefined ? new Map<string, Typed>() : await typedBy(work, about, revision, places)
  if (isRefusal(typed)) return typed
  const numbers = new Map((await linkedNumbers(work, into, all, authorOf(call))).map((n) => [n.link.id, n])), out: unknown[] = []
  for (const { link, kind, at, ...step } of steps) {
    const its = link === undefined ? undefined : numbers.get(link)
    const source = its === undefined ? await sourceOf(work, step.from) : {}
    if (isRefusal(source)) return source
    out.push(its === undefined ? { ...step, ...source, ...(at === undefined ? undefined : typed.get(at)), ...(kind === undefined ? {} : { state: kind }) } : tracedLink(its, step.depth))
  }
  return out
}
const tracedLink = ({ link, ...its }: LinkedNumber, depth: number | undefined): unknown => ({ place: link.shownAt, link: link.id, ...(link.shown === '' ? {} : its.state === 'gone' ? { lastKnown: link.shown } : { value: link.shown }), ...(depth === undefined ? {} : { depth }), ...its })
async function staleIn(work: Work, call: Call, into: Into, links: readonly PlacedLink[]): Promise<Answer['body']> {
  const { moved, notCheckable } = await notCurrentLinks(work, into, links, authorOf(call)), shown = moved.slice(0, mostStale)
  return {
    ...(moved.length === 0 ? {} : { notCurrent: shown }), ...(notCheckable === 0 ? {} : { notCheckable }),
    ...(moved.length > mostStale ? { notes: [`${moved.length - mostStale} more linked numbers are not current. trace shows them all`] } : {}),
  }
}
async function dependentFiles(work: Work, about: About, { after, limit }: Input): Promise<Found | Refusal> {
  const from = Number(after ?? 0), opened = about.draft === undefined ? work.file(about.row.id, 'main') : refuse('unsupported', 'Nothing is linked to a draft. Ask this of the file itself')
  if (!Number.isSafeInteger(from)) return refuse('invalid', 'Send "after" as the last reply gave it')
  if (isRefusal(opened)) return opened
  const all = await everyDependent(work, [opened.held])
  return { revision: opened.held.revision, body: { ...dependentsSaid(all, from, limit), ...(all.length > from + limit ? { next: String(from + limit) } : {}) } }
}
async function approvalState(work: Work, call: Call, id: string): Promise<Answer | Refusal> {
  const its = await work.tx.one(approval.one, { id })
  return its === undefined ? notThere() : { body: { id, type: 'document', what: 'approval', revision: 0, approval: its.state, ...(its.state === 'waiting' ? { approvalUrl: addressToApprove(call.desk.origin, id) } : {}) } }
}
interface Reading { readonly part: ReadPart; readonly links: readonly PlacedLink[]; readonly revision: number; readonly marks: Marks }
async function reading(work: Work, about: About, input: Input, what: ReadKind): Promise<Reading | Refusal> {
  const { role, row, draft: its } = about, branch = its?.draft_id ?? 'main', revision = input.revision ?? now(about), isNow = revision === now(about), ask = { what, place: input.place, after: input.after, limit: input.limit, role: role ?? 'viewer', only: input.only, find: input.find, split: input.split, duplicates: input.duplicates, filterView: input.filterView }
  if (isNow && await isLight(work, about) && (await lostIn(work, about)).length === 0) {
    const opened = work.file(input.id, branch)
    if (isRefusal(opened)) return opened
    const { file } = opened.held, part = file.read(ask)
    return isRefusal(part) ? part : { part, links: what === 'comments' ? [] : file.linksShown(ask.role, input.place), revision: opened.held.revision, marks: marksOf(opened.held, part.marks.keys()) }
  }
  const no = isNow ? undefined : oldEnough(about, revision)
  if (no !== undefined) return no
  const found = await work.apart('read', role ?? '', async () => ({ takes: { of: await shownPaper(work, about, revision), ask }, revision }))
  return isRefusal(found) ? found : { ...found.made, revision: found.revision, marks: isNow ? [{ file: fileOf(row.id, branch), revision: found.revision, marks: Object.fromEntries(found.made.part.marks) }] : [] }
}
async function isLight(work: Work, { row, draft: its }: About): Promise<boolean> {
  return work.isOpen(row.id, its?.draft_id ?? 'main') || ((await work.tx.one(snapshot.before, { artifact: row.id, revision: row.revision }))?.size ?? 0) < heavy
}
async function readingOf(work: Work, call: Call, about: About, input: Input, what: ReadKind): Promise<Found | Refusal> {
  const found = await reading(work, about, input, what)
  if (isRefusal(found)) return found
  const { part: { marks: _, sources: steps, comments, ...part }, links, revision, marks } = found, traced = what === 'trace' ? await sources(work, call, about, revision, links, steps ?? []) : undefined
  if (isRefusal(traced)) return traced
  return { revision, marks, body: { ...part, ...(comments === undefined ? {} : { comments: await named(work, comments) }), ...(traced !== undefined ? { sources: traced } : what === 'comments' ? {} : await staleIn(work, call, intoOf(about, revision), links)) } }
}
async function found(work: Work, call: Call, about: About, role: Role, input: Input, presenting: Presenting): Promise<Found | Refusal> {
  const here = (body: Answer['body'] | Refusal): Found | Refusal => (isRefusal(body) ? body : { revision: now(about), body })
  switch (input.what) {
    case 'items': return refuse('invalid', 'This is a file. Only a workspace or a folder has items')
    case 'approval': return refuse('invalid', 'Name the ID of the approval')
    case 'draft': return here(await readDraft(work, call, about, input))
    case 'presentation': {
      if (about.draft !== undefined || input.revision !== undefined || about.row.gone) return refuse('invalid', 'Choose the current deck')
      const screen = needs(role, 'editor') ?? presenting(call, input.id, input.place)
      return isRefusal(screen) ? screen : { revision: now(about), body: { presentation: screen }, isOnlyALook: true }
    }
    case 'capabilities': return here(operationsOf(about.type, role, call.who.only_reads || about.row.gone, about.draft !== undefined, input.place, input.after, input.limit))
    case 'edits': {
      const listed = editListing(about.type, input.place)
      return isRefusal(listed) ? listed : here({ ...listed, capabilities: { ...about.type.capabilities, endings: about.type.endings } })
    }
    case 'history': return here(needs(role, 'editor') ?? await history(work, about, input))
    case 'comparison': return comparison(work, about, input)
    case 'dependents': return dependentFiles(work, about, input)
    case 'view': return view(work, call, about, role, input)
    case 'picture': return picture(work, call, about, role, input)
    case 'comments': return needs(role, 'commenter') ?? readingOf(work, call, about, input, input.what)
    case 'object': case 'content': case 'outline': case 'trace': return readingOf(work, call, about, input, input.what)
  }
}
const readsNow: ReadonlySet<Input['what']> = new Set<Input['what']>(['content', 'object', 'outline', 'comments', 'trace'])
function fromAddress(origin: string, input: Input): Input {
  const at = addressedBy(origin, input.id)
  return at === undefined ? input : { ...input, ...at, what: at.draft === undefined || input.what !== 'outline' ? input.what : 'draft' }
}
interface Continuation { readonly scope: string; readonly after: string; readonly expires: number }
const traceMemory = 16 * 1024 * 1024
function continuations() {
  const memory = new Map<string, Continuation>()
  function cursor(token: string | undefined, scope: string): string | Refusal | undefined {
    if (token === undefined) return undefined
    const prior = memory.get(token)
    if (prior === undefined || prior.scope !== scope || prior.expires <= Date.now()) return refuse('changed_since', 'This list changed or expired. Read it again from the beginning')
    return prior.after
  }
  function continuing(scope: string, input: Answer['body'], marks: Marks = []): Answer | Refusal {
    const { next, ...body } = input, trace = body['what'] === 'trace'
    if (typeof next !== 'string') return { body: trace ? { ...body, complete: true } : body, marks }
    if (next.length > traceMemory) return refuse('too_large', 'The trace is too large to continue. Trace a smaller area')
    const token = freshKey('trace'), time = Date.now()
    let held = next.length
    for (const [key, entry] of memory) { if (entry.expires <= time) memory.delete(key); else held += entry.after.length }
    for (const [key, entry] of memory) {
      if (held <= traceMemory && memory.size < 500) break
      held -= entry.after.length
      memory.delete(key)
    }
    memory.set(token, { scope, after: next, expires: time + 300_000 })
    return { body: { ...body, ...(trace ? { complete: false, stopped: body['stopped'] ?? 'page_limit' } : {}), next: token }, marks }
  }
  return { cursor, continuing }
}
export const fetch = (presenting: Presenting, { cursor, continuing } = continuations()): Carried => carry(actions.fetch, {
  wants: (input: Input, isOpen) => (input.revision === undefined && readsNow.has(input.what) && isOpen(input.id, input.draft ?? 'main') ? [{ artifact: input.id, branch: input.draft ?? 'main', how: 'look' as const }] : []),
  run: async (work, call, asked: Input) => {
    const input = fromAddress(call.desk.origin, asked)
    if (input.filterView !== undefined && (input.what !== 'object' || input.find !== undefined || input.duplicates !== undefined || input.split !== undefined || input.place === undefined)) return refuse('invalid', 'Use a private view on a single spreadsheet object range')
    if (input.duplicates !== undefined && (input.what !== 'object' || input.find !== undefined || input.split !== undefined || input.place === undefined)) return refuse('invalid', 'Preview duplicates with an object read on one range without find or split')
    if (input.split !== undefined && (input.what !== 'object' || input.find !== undefined || input.place === undefined)) return refuse('invalid', 'Preview a split with an object read on one column without find')
    if (input.find !== undefined && input.what !== 'object') return refuse('invalid', 'Use find with a spreadsheet object read')
    if (input.what === 'capabilities') {
      if (input.revision !== undefined || input.since !== undefined || input.only !== undefined || input.places !== undefined) return refuse('invalid', 'Capabilities describe current access. Supply a file ID or installed kind and optionally one operation in place')
      const installed = work.world.types.get(input.id)
      if (installed !== undefined) {
        if (input.draft !== undefined) return refuse('invalid', 'Use a file ID to inspect a draft')
        const scope = JSON.stringify([input.what, call.who.organisation_id, call.who.session_id, call.who.person_id, input.id, input.place])
        const after = cursor(input.after, scope)
        if (isRefusal(after)) return after
        const page = operationsOf(installed, undefined, call.who.only_reads, false, input.place, after, input.limit)
        return isRefusal(page) ? page : continuing(scope, { id: input.id, type: installed.name, what: input.what, revision: 0, ...page })
      }
      if (!input.id.startsWith('a_')) return refuse('unsupported', 'Choose an installed file kind or an accessible file ID')
    }
    if (input.id.startsWith('p_')) return approvalState(work, call, input.id)
    if (input.id.startsWith('w_') || input.id.startsWith('f_')) return readFolder(work, call, input)
    const branch = await branchOf(work, input)
    if (isRefusal(branch)) return branch
    const about = await (input.revision === undefined ? asOfToday(work, input.id, branch, authorOf(call)) : work.about(input.id, branch))
    if (isRefusal(about)) return about
    const { role, row } = about
    if (role === undefined || (row.gone && role !== 'owner')) return notThere()
    if ((input.find !== undefined || input.split !== undefined || input.duplicates !== undefined || input.filterView !== undefined) && row.type !== 'spreadsheet') return refuse('invalid', 'Choose a spreadsheet for cell search')
    if (input.what === 'trace' || input.what === 'capabilities' || input.what === 'object') {
      const scope = JSON.stringify([input.what, call.who.organisation_id, call.who.session_id, call.who.person_id, role, input.id, branch, input.revision ?? now(about), input.place, input.only, input.find, input.split, input.duplicates, input.filterView])
      const after = cursor(input.after, scope)
      if (isRefusal(after)) return after
      const answer = await found(work, call, about, role, { ...input, after }, presenting)
      if (isRefusal(answer)) return answer
      return continuing(scope, { id: row.id, type: row.type, what: input.what, title: row.title, revision: answer.revision, ...answer.body }, answer.marks)
    }
    const answer = await found(work, call, about, role, input, presenting)
    return isRefusal(answer) ? answer : { body: { id: row.id, type: row.type, what: input.what, title: row.title, revision: answer.revision, ...answer.body }, marks: answer.marks ?? [], ...(answer.isOnlyALook === true ? { isOnlyALook: true } : {}) }
  },
})
async function named(work: Work, comments: NonNullable<ReadPart['comments']>): Promise<ReadPart['comments']> {
  const names = new Map((await work.tx.all(person.some, { ids: [...new Set(comments.map((c) => c.by))] })).map((p) => [p.id, p.name]))
  return comments.map((c) => ({ ...c, by: names.get(c.by) ?? c.by }))
}
