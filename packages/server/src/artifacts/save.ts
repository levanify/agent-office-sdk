import { atLeast, ChangeId, isRefusal, namesInShort, placeFrom, placesIn, refuse, RequestId, Revision, standing, UserText, type Attempt, type Change, type Context, type Guard, type PictureCutter, type LinkedRange, type RawEdit, type Recorded, type Refusal, type Role, type StoredEdit, type SettleContext, type Unsettled, type Touch, Address, ArtifactId } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { change as changes } from '../store/change.ts'
import { draftFile } from '../store/draft-file.ts'
import { job } from '../store/job.ts'
import type { Decided } from '../store/review-item.ts'
import { upload } from '../store/upload.ts'
import { workspace } from '../store/workspace.ts'
import { sharing } from '../store/together/sharing.ts'
import { freshId } from '../store/together/transaction.ts'
import { limits } from '../access/limits.data.ts'
import { nameOfFile, packed, type HeldFile } from './held.ts'
import { NeedMore, type About, type Opened, type Wanted, type Work } from './keeper.ts'
import { keepLinks } from './links.ts'
import { paperOf } from './paper.ts'
import { keepSearch } from './entries.ts'
import { keepSources } from './source-files.ts'
import { PicturesCut } from './pictures-cut.ts'
import { packedWays, trailOf, type Trail } from './trails.ts'

export interface Author { readonly via: Change['via']; readonly connection: string; readonly request: string; readonly changeId: string }
export type Judge = (touches: readonly Touch[]) => Refusal | undefined
type Making = (held: HeldFile, context: Context, settle: SettleContext) => Recorded | Attempt | Refusal
export interface GoesBack { readonly edits: readonly StoredEdit[]; readonly startsFrom: readonly unknown[] }
export interface Plan {
  readonly author: Author
  readonly says: string | (() => string)
  readonly undoes?: readonly string[]
  readonly relied?: unknown
  readonly decided?: readonly Decided[]
  readonly judge: Judge | undefined
  readonly endsSignature: (opened: Opened) => Refusal | undefined
  readonly makesAgain?: boolean
  readonly make: Making | GoesBack
}
export const snapshotEvery = 200

const zoned = (at: Date, zone: string): string => {
  const parts = new Map(new Intl.DateTimeFormat('en-GB', { timeZone: zone, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23' }).formatToParts(at).map((p) => [p.type, p.value]))
  const of = (name: Intl.DateTimeFormatPartTypes): string => parts.get(name) ?? '00'
  return `${of('year')}-${of('month')}-${of('day')}T${of('hour')}:${of('minute')}:${of('second')}`
}
export async function zonedNow(work: Work, id: string): Promise<string> { return zoned(work.world.now(), (await work.tx.one(workspace.one, { id }))?.zone ?? 'UTC') }
export const guardFor = (opened: Opened, role: Role, judge: Judge, editsNeed: Role = 'editor'): Guard => ({
  allow: (touches, edit) => {
    const needs = opened.type.edits.find((e) => e.name === edit)?.role ?? editsNeed
    return atLeast(role, needs) ? judge(touches) : refuse('not_allowed', `${edit} needs the role ${needs}`)
  },
  meant: judge,
})
const isInside = /^[a-z]{1,2}_/
function placeInWords(held: HeldFile, touch: Touch): string | undefined {
  const place = 'writes' in touch ? touch.writes : 'uses' in touch ? touch.uses : 'joins' in touch ? touch.joins : undefined, last = place === undefined ? undefined : placesIn(place).at(-1)
  return place === undefined ? 'this place' : held.file.shownAt(place) ?? (last === undefined || isInside.test(last) ? undefined : last)
}
const mostNamed = 5
export class ChangedByOthers {
  readonly #held: HeldFile
  readonly #after: number
  readonly #leaveOut: (change: Change) => boolean
  readonly #met = new Map<Change, Set<string>>()
  constructor(held: HeldFile, after: number, leaveOut: (change: Change) => boolean) { this.#held = held; this.#after = after; this.#leaveOut = leaveOut }
  meets(touches: readonly Touch[]): void {
    const held = this.#held
    for (const other of standing(held.after(this.#after))) {
      const theirs = other.recorded.touched
      if (theirs.length === 0 || this.#leaveOut(other) || !held.file.clashes(touches, theirs)) continue
      const clashing = touches.filter((t) => held.file.clashes([t], theirs)), written = clashing.filter((t) => 'writes' in t), places = this.#met.get(other) ?? new Set()
      for (const t of written.length > 0 ? written : clashing) { const named = placeInWords(held, t); if (named !== undefined) places.add(named) }
      this.#met.set(other, places)
    }
  }
  get refusal(): Refusal | undefined {
    const all = [...this.#met].sort(([a], [b]) => b.revision - a.revision), shown = all.slice(0, mostNamed).map(([other, places]) => `${other.byName} has changed ${places.size === 0 ? 'something that is gone now' : namesInShort([...places])} since, in version ${other.revision}${other.says === '' ? '' : `: ${other.says}`}`)
    return shown.length === 0 ? undefined : refuse('changed_since', [...shown, ...(all.length > mostNamed ? [`${all.length - mostNamed} more changes are in the way`] : [])].join('. '))
  }
}
export function someoneElse(held: HeldFile, touches: readonly Touch[], after: number, leaveOut: (change: Change) => boolean): Refusal | undefined {
  const others = new ChangedByOthers(held, after, leaveOut)
  others.meets(touches)
  return others.refusal
}
export function someoneHolds(held: HeldFile, touches: readonly Touch[], connection: string): Refusal | undefined {
  for (const hold of held.holds.values()) if (hold.connection !== connection && held.file.clashes(touches, [{ uses: hold.place, what: 'content' }])) return refuse('locked', `${hold.name} is typing in ${held.file.shownAt(hold.place) ?? 'this place'}`)
  return undefined
}

interface Lacks { readonly file: (id: string, branch: string) => void; readonly upload: (id: string) => void; readonly allMayEdit?: (id: string) => boolean; readonly cut?: PictureCutter; readonly trail?: (source: Opened) => Trail | undefined }
interface Beside { readonly draft: string; readonly files: ReadonlySet<string> }
export function contextFor(work: Work, role: Role | undefined, now: string, brought: ReadonlyMap<string, Uint8Array | undefined>, lacks: Lacks, beside: Beside = { draft: 'main', files: new Set() }): Context {
  const { who } = work.asking
  const opened = (id: string): Opened | undefined => {
    const branch = beside.files.has(id) ? beside.draft : 'main', source = work.opened(id, branch)
    if (source === undefined && !work.asked(id, branch)) lacks.file(id, branch)
    return source?.role === undefined ? undefined : source
  }
  return {
    ids: { next: () => freshId('x').slice(2) }, author: who?.person_id ?? 'Agent Office', authorName: who?.person ?? 'Agent Office', isOwner: role === 'owner', now,
    upload: (id) => { if (!brought.has(id)) lacks.upload(id); return brought.get(id) },
    linked: (id, address, since): LinkedRange | 'gone' | undefined => {
      const source = opened(id), trail = source === undefined ? undefined : lacks.trail?.(source)
      if (source === undefined) return undefined
      const at = since === undefined || trail === undefined ? address : trail.follow(placeFrom(address), since), value = at === undefined || source.row.gone ? undefined : source.held.file.valueAt(at)
      return value === undefined ? 'gone' : { ...value, mark: trail?.asLinked(value.mark) ?? value.mark, artifact: ArtifactId.parse(id), address: Address.parse(value.at ?? address), revision: source.draft?.began_at ?? source.held.revision, ...(since !== undefined && trail?.hasMoved(placeFrom(address), since) === true ? { hasMoved: true } : {}) }
    },
    source: (id, revision) => { const its = opened(id); return its?.role === undefined || its.row.gone || its.draft !== undefined || its.held.revision !== revision ? undefined : { file: its.held.file.shownTo(its.role, lacks.cut), allMayEdit: lacks.allMayEdit ?? (() => false) } },
    cut: lacks.cut,
  }
}

async function bytesOf(work: Work, id: string): Promise<Uint8Array | undefined> {
  const path = (await work.tx.one(upload.one, { id }))?.path
  return path === null || path === undefined ? undefined : work.world.files.get(work.asking.organisation, path)
}
const numbered = ({ refusal, index }: Attempt): Refusal => (index === 0 ? refusal : refuse(refusal.refused, `Edit ${index + 1}: ${refusal.message}`))
const spot = limits.work.onTheSpot
function judged({ file }: HeldFile, made: Recorded, judge: Judge | undefined): Recorded | Refusal {
  file.replay(made)
  const no = judge?.(made.touched)
  if (no !== undefined) file.takeBack(made)
  return no ?? made
}
async function calculated(work: Work, opened: Opened, unsettled: Unsettled, settle: SettleContext, which: string, judge?: Judge): Promise<Recorded | Refusal> {
  const { held } = opened, done = await work.apart('calculate', which, async () => ({ takes: { of: await paperOf(work, opened, held.revision), unsettled, settle: { ...settle, atMost: limits.work.apart } }, revision: held.revision }))
  return isRefusal(done) ? done : judged(held, done.made, judge)
}
const mostHere = 1_000
async function wentBack(work: Work, opened: Opened, now: string, { edits, startsFrom }: GoesBack, judge: Judge | undefined): Promise<Recorded | Refusal> {
  const { held, row } = opened, settle = { now, fresh: 'no' } as const, guard = guardFor(opened, opened.role ?? 'viewer', judge ?? (() => undefined))
  if (edits.length <= mostHere) return made(work, opened, now, { judge, make: (its, _context, here) => its.file.accept(edits, here, guard, 'undo', startsFrom) })
  const done = await work.apart('goBack', `${row.id}@${held.revision}`, async () => ({ takes: { of: await paperOf(work, opened, held.revision), edits, startsFrom, settle: { ...settle, atMost: limits.work.apart } }, revision: held.revision }))
  if (isRefusal(done)) return done
  for (const name of new Set(done.made.edits.map((e) => e.edit))) { const no = guard.allow?.([], name, 0); if (no !== undefined) return no }
  return judged(held, done.made, judge)
}
async function made(work: Work, opened: Opened, now: string, { make, judge, makesAgain = false }: Pick<Plan, 'judge' | 'makesAgain'> & { readonly make: Making }): Promise<Recorded | Refusal> {
  const { held, row, role, draft } = opened, which = `${row.id}/${held.key.branch}@${held.revision} ${role ?? ''}`, there = work.workedOut('calculate', which), settle = { now, fresh: 'no' } as const, brought = new Map<string, Uint8Array | undefined>(), everybody = new Map<string, boolean>(), trails = new Map<string, Trail>(), pictures = new PicturesCut()
  const result = there === undefined ? undefined : isRefusal(there) ? there : () => judged(held, there.made, judge)
  if (result !== undefined && (isRefusal(result) || !makesAgain)) return isRefusal(result) ? result : result()
  const beside = draft === undefined ? undefined : { draft: draft.draft_id, files: new Set((await work.tx.all(draftFile.of, { draft: draft.draft_id })).map((f) => f.artifact_id)) }
  for (;;) {
    const files: Wanted[] = [], uploads = new Set<string>(), asked = new Set<string>(), followed = new Map<string, Opened>(), trail = (source: Opened): Trail | undefined => { const name = nameOfFile(source.held.key); if (!trails.has(name)) followed.set(name, source); return trails.get(name) }, allMayEdit = (id: string): boolean => { const known = everybody.get(id); if (known === undefined) asked.add(id); return known ?? false }, lacks: Lacks = { allMayEdit, trail, cut: pictures.again(), file: (id, branch) => { files.push({ artifact: id, branch, how: 'source' }) }, upload: (id) => { uploads.add(id) } }
    const tried = make(opened.held, contextFor(work, opened.role, now, brought, lacks, beside), { ...settle, atMost: spot })
    const isSettled = files.length === 0 && uploads.size === 0 && asked.size === 0 && followed.size === 0
    if (isSettled && pictures.isComplete) return isRefusal(tried) || !('refusal' in tried) ? tried : tried.unsettled === undefined ? numbered(tried) : result === undefined ? calculated(work, opened, tried.unsettled, settle, which, judge) : result()
    if (!isRefusal(tried) && !('refusal' in tried)) opened.held.file.takeBack(tried)
    if (files.length > 0) throw new NeedMore(files)
    const no = isSettled ? await pictures.cutNow(work) : undefined
    if (no !== undefined) return no
    for (const id of uploads) brought.set(id, await bytesOf(work, id))
    for (const [name, source] of followed) trails.set(name, await trailOf(work, source, 0))
    for (const id of asked) everybody.set(id, (await work.tx.all(sharing.cannotRead, { artifact: row.id, source: id, role: 3 })).length === 0)
  }
}
export function resolvedAt(held: HeldFile, base: number, edits: readonly RawEdit[], context: Context, settle: SettleContext): Pick<Unsettled, 'edits' | 'touched'> | Attempt {
  return held.asOf(base, () => {
    const tried = held.file.request(edits, context, settle)
    if ('refusal' in tried) return tried.unsettled ?? tried
    held.file.takeBack(tried)
    return tried
  })
}

const isElsewhere = (work: Work, { server, server_live: isLive }: Opened['row']): boolean => isLive && server !== work.world.server
export async function claim(work: Work, { row, held }: Opened): Promise<Refusal | undefined> {
  const { server, leaseSeconds } = work.world, isOurs = row.server === server
  if (!(isOurs && row.server_live) && await work.tx.tell(artifact.renew, { id: row.id, server, lease: leaseSeconds }) === 0) return refuse('moved', 'Another server has this file open just now. Try again in a moment')
  held.owned(isOurs ? row.server_number : row.server_number + 1)
  return undefined
}
async function mayWrite(work: Work, opened: Opened): Promise<Refusal | undefined> {
  const { row, held } = opened
  if (!isElsewhere(work, row)) return claim(work, opened)
  held.beside(row.server_number, new Map(Object.entries(row.typing).filter(([, { branch }]) => branch === held.key.branch)))
  return undefined
}
async function keepRevision(work: Work, { row, held, draft }: Opened, revision: number, settled: string | null): Promise<boolean> {
  const before = revision - 1, { server, leaseSeconds: lease } = work.world, isBeside = isElsewhere(work, row)
  if (isBeside) await work.tx.one(artifact.tellOwner, { file: nameOfFile(held.key) })
  if (draft !== undefined) return await work.tx.tell(draftFile.saved, { draft: draft.draft_id, artifact: row.id, revision, before }) === 1
  return await (isBeside ? work.tx.tell(artifact.savedBeside, { id: row.id, revision, before, number: held.number, settled }) : work.tx.tell(artifact.saved, { id: row.id, revision, before, server, lease, number: held.number, settled })) === 1
}
async function write(work: Work, opened: Opened, recorded: Recorded, plan: Omit<Plan, 'make' | 'judge' | 'endsSignature'>, settledOn: string | null): Promise<Change> {
  const { held, row, agreed } = opened, { who } = work.asking, revision = held.revision + 1
  if (who === undefined) throw new Error('A change needs somebody who makes it')
  const change: Change = {
    id: ChangeId.parse(freshId('h')), revision: Revision.parse(revision), changeId: plan.author.changeId, by: agreed?.id ?? who.person_id, byName: agreed?.name ?? who.person, via: plan.author.via, session: plan.author.connection, at: work.world.now().toISOString(),
    requestId: RequestId.parse(plan.author.request), undoes: (plan.undoes ?? []).map((id) => ChangeId.parse(id)), says: UserText.parse(worded(plan.says)), recorded,
  }
  work.did(held, change)
  await work.tx.tell(changes.add, {
    artifact: row.id, branch: held.key.branch, revision, id: change.id, changeId: change.changeId, person: agreed?.id ?? null, via: change.via, connection: change.session, request: change.requestId, undoes: change.undoes, says: change.says, at: change.at, moved: recorded.moved,
    recorded: packed(recorded), relied: plan.relied === undefined ? null : JSON.stringify(plan.relied), decided: plan.decided === undefined ? null : JSON.stringify(plan.decided), edited: recorded.edits.length > 0, went: packedWays(opened.type.wentIn(recorded)),
  })
  if (!await keepRevision(work, opened, revision, settledOn)) throw new Error('Another server saved this version')
  return change
}

const isDue = ({ settled_on: on }: Opened['row'], today: string): boolean => on === null || on < today
const isOld = ({ row, held }: Opened, today: string): boolean => isDue(row, today) && held.revision === row.revision
type By = () => Promise<Author>
async function settleDay(work: Work, opened: Opened, by: By, now: string): Promise<void> {
  const { held } = opened, today = now.slice(0, 10), here = held.file.settle({ now, fresh: 'day', atMost: spot })
  if (here.unfinished === true) held.file.takeBack({ undo: [], resultsBefore: here.before })
  const apart = here.unfinished === true ? await calculated(work, opened, { edits: [], undo: [], touched: [], startsFrom: [] }, { now, fresh: 'day' }, `${opened.row.id} ${today}`) : undefined
  if (isRefusal(apart)) { await work.tx.tell(artifact.settled, { id: opened.row.id, on: today }); return }
  const settled = apart === undefined ? here : { after: apart.results, before: apart.resultsBefore, count: apart.moved }
  if (settled.after === undefined) { await work.tx.tell(artifact.settled, { id: opened.row.id, on: today }); return }
  const recorded: Recorded = { edits: [], undo: [], touched: [], results: settled.after, resultsBefore: settled.before, moved: settled.count }
  await write(work, opened, recorded, { author: { ...await by(), via: 'system' }, says: `Calculated for ${today}` }, today)
}
export async function freshen(work: Work, { row, draft }: About, by: By): Promise<boolean> {
  const now = await zonedNow(work, row.workspace_id)
  if (draft !== undefined || row.gone || row.signature === 'holds' || !isDue(row, now.slice(0, 10))) return false
  const held = work.file(row.id, 'main', 'save')
  if (isRefusal(held) || !isOld(held, now.slice(0, 10)) || await claim(work, held) !== undefined) return false
  await settleDay(work, held, by, now)
  await keepLinks(work, held)
  await keepSearch(work, held)
  return true
}
export async function asOfToday(work: Work, id: string, branch: string, author: Author): Promise<About | Refusal> {
  const about = await work.about(id, branch)
  return isRefusal(about) || !await freshen(work, about, () => Promise.resolve(author)) ? about : work.about(id, branch)
}
const ending = 'This ended the digital signature that the file came with'
const worded = (says: Plan['says']): string => (typeof says === 'string' ? says : says())
export async function tellHistory(work: Work, opened: Opened, author: Author, says: string): Promise<Change | Refusal> {
  return await mayWrite(work, opened) ?? write(work, opened, { edits: [], undo: [], touched: [], results: undefined, resultsBefore: undefined, moved: 0 }, { author, says }, null)
}
export async function endSignature(work: Work, opened: Opened, author: Author): Promise<Change | Refusal> {
  const change = await tellHistory(work, opened, author, ending)
  if (isRefusal(change)) return change
  await work.tx.tell(artifact.signatureEnded, { id: opened.row.id })
  return change
}
export async function save(work: Work, opened: Opened, plan: Plan): Promise<Change | Refusal> {
  const { held, row, draft } = opened, now = await zonedNow(work, opened.row.workspace_id), today = now.slice(0, 10)
  const taken = await mayWrite(work, opened)
  if (taken !== undefined) return taken
  const isWhole = draft === undefined && row.signature === 'holds'
  if (draft === undefined && !isWhole && isOld(opened, today)) await settleDay(work, opened, () => Promise.resolve(plan.author), now)
  const cited = held.file.cites(), { make } = plan, recorded = typeof make === 'function' ? await made(work, opened, now, { ...plan, make }) : await wentBack(work, opened, now, make, plan.judge)
  if (isRefusal(recorded)) return recorded
  const ends = isWhole && recorded.edits.length > 0, change = await write(work, opened, recorded, ends ? { ...plan, says: () => `${worded(plan.says)}. ${ending}` } : plan, draft === undefined && !isWhole ? today : null), shut = ends ? plan.endsSignature(opened) : undefined
  if (shut !== undefined) return shut
  if (ends) await work.tx.tell(artifact.signatureEnded, { id: row.id })
  const no = await keepSources(work, held.key, held.file.cites(), cited)
  if (no !== undefined) return no
  if (draft === undefined) {
    await keepLinks(work, opened)
    await keepSearch(work, opened)
    if (held.revision % snapshotEvery === 0) await work.tx.tell(job.care, { id: freshId('j'), what: 'save a snapshot', about: row.id, seconds: 0 })
  }
  return change
}
