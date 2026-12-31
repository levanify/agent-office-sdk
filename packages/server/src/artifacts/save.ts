import type { Trouble } from '../artifacts/trouble.ts'
import { Effect, Schema } from 'effect'
import {
  ChangeId,
  isRefusal,
  refuse,
  RequestId,
  Revision,
  UserText,
  type Attempt,
  type Change,
  type Context,
  type EditPrincipal,
  type Recorded,
  type Refusal,
  type StoredEdit,
  type Settling,
  type Touch,
} from '@office/core'
import { artifact } from '../store/artifact.ts'
import { change as changes } from '../store/change.ts'
import { draftFile } from '../store/draft-file.ts'
import { job } from '../store/job.ts'
import { type Decided } from '../store/review-item.ts'
import { workspace } from '../store/workspace.ts'
import { freshId } from '../store/together/transaction.ts'
import { limits } from '../access/limits.data.ts'
import { nameOfFile, written, type HeldFile } from './held.ts'
import { type About, type Opened, type Work } from './keeper.ts'
import type { BoundEditor } from './bound-editor.ts'
import { keepLinks } from './links.ts'
import { keepSearch } from './entries.ts'
import { replaceBates } from './pdf-bates.ts'
import { keepSources } from './source-files.ts'
import { packedWays } from './trails.ts'
import { made, calculated, wentBack } from './prepare-change.ts'
export { guardFor, ChangedByOthers, someoneElse, someoneHolds } from './change-conflicts.ts'
export { contextFor, resolvedAt } from './prepare-change.ts'
export interface Author {
  readonly via: Change['via']
  readonly connection: string
  readonly request: string
  readonly changeId: string
}
export type Judge = (touches: readonly Touch[]) => Refusal | undefined
export type Making = (held: HeldFile, context: Context, settle: Settling) => Recorded | Attempt | Refusal
export interface GoesBack {
  readonly editor: BoundEditor
  readonly edits: readonly StoredEdit[]
  readonly startsFrom: readonly unknown[]
}
export interface Plan {
  readonly author: Author
  readonly says: string | (() => string)
  readonly undoes?: readonly string[]
  readonly relied?: unknown
  readonly decided?: readonly Decided[]
  readonly judge: Judge | undefined
  readonly endsSignature: (opened: Opened) => Refusal | undefined
  readonly principal?: EditPrincipal | undefined
  readonly makesAgain?: boolean
  readonly make: Making | GoesBack
}
export const snapshotEvery = 200
export const snapshotEveryWeight = 100e6
const copiesDue = (weight: number): number => Math.floor(weight / snapshotEveryWeight)

const zoned = (at: Date, zone: string): string => {
  const parts = new Map(
    new Intl.DateTimeFormat('en-GB', {
      timeZone: zone,
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hourCycle: 'h23',
    })
      .formatToParts(at)
      .map((p) => [p.type, p.value]),
  )
  const of = (name: Intl.DateTimeFormatPartTypes): string => parts.get(name) ?? '00'
  return `${of('year')}-${of('month')}-${of('day')}T${of('hour')}:${of('minute')}:${of('second')}`
}
export const zonedNow = Effect.fn('zonedNow')(function* (work: Work, id: string): Effect.fn.Return<string, Trouble> {
  return zoned(work.world.now(), (yield* work.tx.one(workspace.one, { id }))?.zone ?? 'UTC')
})
const isElsewhere = (work: Work, { server, server_live: isLive }: Opened['row']): boolean =>
  isLive && server !== work.world.server
export const claim = Effect.fn('claim')(function* (
  work: Work,
  { row, held }: Opened,
): Effect.fn.Return<Refusal | undefined, Trouble> {
  const { server, leaseSeconds } = work.world,
    isOurs = row.server === server
  if (
    !(isOurs && row.server_live) &&
    (yield* work.tx.tell(artifact.renew, { id: row.id, server, lease: leaseSeconds })) === 0
  )
    return refuse('moved', 'Another server has this file open just now. Try again in a moment')
  held.owned(isOurs ? row.server_number : row.server_number + 1)
  return undefined
})
const mayWrite = Effect.fn('mayWrite')(function* (
  work: Work,
  opened: Opened,
): Effect.fn.Return<Refusal | undefined, Trouble> {
  const { row, held } = opened
  if (!isElsewhere(work, row)) return yield* claim(work, opened)
  held.beside(
    row.server_number,
    new Map(Object.entries(row.typing).filter(([, { branch }]) => branch === held.key.branch)),
  )
  return undefined
})
const keepRevision = Effect.fn('keepRevision')(function* (
  work: Work,
  { row, held, draft }: Opened,
  revision: number,
  settled: string | null,
): Effect.fn.Return<boolean, Trouble> {
  const before = revision - 1,
    { server, leaseSeconds: lease } = work.world,
    isBeside = isElsewhere(work, row)
  if (isBeside) yield* work.tx.one(artifact.tellOwner, { file: nameOfFile(held.key) })
  if (draft !== undefined)
    return (yield* work.tx.tell(draftFile.saved, { draft: draft.draft_id, artifact: row.id, revision, before })) === 1
  return (
    (yield* isBeside
      ? work.tx.tell(artifact.savedBeside, { id: row.id, revision, before, number: held.number, settled })
      : work.tx.tell(artifact.saved, {
          id: row.id,
          revision,
          before,
          server,
          lease,
          number: held.number,
          settled,
        })) === 1
  )
})
const write = Effect.fn('write')(function* (
  work: Work,
  opened: Opened,
  recorded: Recorded,
  plan: Omit<Plan, 'make' | 'judge' | 'endsSignature'>,
  settledOn: string | null,
): Effect.fn.Return<Change, Trouble> {
  const { held, row, agreed } = opened,
    { who } = work.asking,
    revision = held.revision + 1
  if (who === undefined) throw new Error('A change needs somebody who makes it')
  const change: Change = {
    id: Schema.decodeUnknownSync(ChangeId)(freshId('h')),
    revision: Schema.decodeUnknownSync(Revision)(revision),
    changeId: plan.author.changeId,
    by: agreed?.id ?? who.person_id,
    byName: agreed?.name ?? who.person,
    via: plan.author.via,
    session: plan.author.connection,
    at: work.world.now().toISOString(),
    requestId: Schema.decodeUnknownSync(RequestId)(plan.author.request),
    undoes: (plan.undoes ?? []).map((id) => Schema.decodeUnknownSync(ChangeId)(id)),
    says: Schema.decodeUnknownSync(UserText)(worded(plan.says)),
    recorded,
  }
  const { bytes, weight } = written(recorded)
  work.did(held, change, weight)
  yield* work.tx.tell(changes.add, {
    artifact: row.id,
    branch: held.key.branch,
    revision,
    id: change.id,
    changeId: change.changeId,
    person: agreed?.id ?? null,
    via: change.via,
    connection: change.session,
    request: change.requestId,
    undoes: change.undoes,
    says: change.says,
    at: change.at,
    moved: recorded.moved,
    recorded: bytes,
    relied: plan.relied === undefined ? null : JSON.stringify(plan.relied),
    decided: plan.decided === undefined ? null : JSON.stringify(plan.decided),
    edited: recorded.edits.length > 0,
    went: packedWays(opened.type.wentIn(recorded)),
  })
  if (!(yield* keepRevision(work, opened, revision, settledOn))) throw new Error('Another server saved this version')
  return change
})

const isDue = ({ settled_on: on }: Opened['row'], today: string): boolean => on === null || on < today
const isOld = ({ row, held }: Opened, today: string): boolean => isDue(row, today) && held.revision === row.revision
type By = () => Effect.Effect<Author, Trouble>
const settleDay = Effect.fn('settleDay')(function* (
  work: Work,
  opened: Opened,
  by: By,
  now: string,
): Effect.fn.Return<void, Trouble> {
  const { held } = opened,
    today = now.slice(0, 10),
    here = held.file.settle({ now, fresh: 'day', atMost: limits.work.onTheSpot })
  if (here.unfinished === true) held.file.takeBack({ undo: [], resultsBefore: here.before })
  const apart =
    here.unfinished === true
      ? yield* calculated(
          work,
          opened,
          { edits: [], undo: [], touched: [], startsFrom: [] },
          { now, fresh: 'day' },
          `${opened.row.id} ${today}`,
        )
      : undefined
  if (isRefusal(apart)) {
    yield* work.tx.tell(artifact.settled, { id: opened.row.id, on: today })
    return
  }
  const settled = apart === undefined ? here : { after: apart.results, before: apart.resultsBefore, count: apart.moved }
  if (settled.after === undefined) {
    yield* work.tx.tell(artifact.settled, { id: opened.row.id, on: today })
    return
  }
  const recorded: Recorded = {
    edits: [],
    undo: [],
    touched: [],
    results: settled.after,
    resultsBefore: settled.before,
    moved: settled.count,
  }
  yield* write(
    work,
    opened,
    recorded,
    { author: { ...(yield* by()), via: 'system' }, says: `Calculated for ${today}` },
    today,
  )
})
export const freshen = Effect.fn('freshen')(function* (
  work: Work,
  { row, draft }: About,
  by: By,
): Effect.fn.Return<boolean, Trouble> {
  const now = yield* zonedNow(work, row.workspace_id)
  if (draft !== undefined || row.gone || row.signature === 'holds' || !isDue(row, now.slice(0, 10))) return false
  const held = yield* work.file(row.id, 'main', 'save')
  if (isRefusal(held) || !isOld(held, now.slice(0, 10)) || (yield* claim(work, held)) !== undefined) return false
  yield* settleDay(work, held, by, now)
  yield* keepLinks(work, held)
  yield* keepSearch(work, held)
  return true
})
export const asOfToday = Effect.fn('asOfToday')(function* (
  work: Work,
  id: string,
  branch: string,
  author: Author,
): Effect.fn.Return<About | Refusal, Trouble> {
  const about = yield* work.about(id, branch)
  return isRefusal(about) || !(yield* freshen(work, about, () => Effect.succeed(author)))
    ? about
    : yield* work.about(id, branch)
})
const ending = 'This ended the digital signature that the file came with'
const worded = (says: Plan['says']): string => (typeof says === 'string' ? says : says())
export const tellHistory = Effect.fn('tellHistory')(function* (
  work: Work,
  opened: Opened,
  author: Author,
  says: string,
): Effect.fn.Return<Change | Refusal, Trouble> {
  return (
    (yield* mayWrite(work, opened)) ??
    (yield* write(
      work,
      opened,
      { edits: [], undo: [], touched: [], results: undefined, resultsBefore: undefined, moved: 0 },
      { author, says },
      null,
    ))
  )
})
export const endSignature = Effect.fn('endSignature')(function* (
  work: Work,
  opened: Opened,
  author: Author,
): Effect.fn.Return<Change | Refusal, Trouble> {
  const change = yield* tellHistory(work, opened, author, ending)
  if (isRefusal(change)) return change
  yield* work.tx.tell(artifact.signatureEnded, { id: opened.row.id })
  return change
})
export const save = Effect.fn('save')(function* (
  work: Work,
  opened: Opened,
  plan: Plan,
): Effect.fn.Return<Change | Refusal, Trouble> {
  const { held, row, draft } = opened,
    now = yield* zonedNow(work, opened.row.workspace_id),
    today = now.slice(0, 10)
  const taken = yield* mayWrite(work, opened)
  if (taken !== undefined) return taken
  const isWhole = draft === undefined && row.signature === 'holds'
  if (draft === undefined && !isWhole && isOld(opened, today))
    yield* settleDay(work, opened, () => Effect.succeed(plan.author), now)
  const cited = held.file.cites(),
    due = copiesDue(held.weightSinceCopy),
    { make } = plan,
    recorded =
      typeof make === 'function'
        ? yield* made(work, opened, now, { ...plan, make })
        : yield* wentBack(work, opened, now, make, plan.judge)
  if (isRefusal(recorded)) return recorded
  const ends = isWhole && recorded.edits.length > 0,
    change = yield* write(
      work,
      opened,
      recorded,
      ends ? { ...plan, says: () => `${worded(plan.says)}. ${ending}` } : plan,
      draft === undefined && !isWhole ? today : null,
    ),
    shut = ends ? plan.endsSignature(opened) : undefined
  if (shut !== undefined) return shut
  if (ends) yield* work.tx.tell(artifact.signatureEnded, { id: row.id })
  if (draft === undefined && row.type === 'pdf' && recorded.edits.some((item) => item.edit === 'bates')) {
    if (held.file.pdfBates === undefined) return refuse('unsupported', 'This PDF provider cannot reserve Bates labels')
    const issue = yield* replaceBates(work, row.id, held.file.pdfBates())
    if (issue !== undefined) return issue
  }
  const no = yield* keepSources(work, held.key, held.file.cites(), cited)
  if (no !== undefined) return no
  if (draft === undefined) {
    yield* keepLinks(work, opened)
    yield* keepSearch(work, opened)
    if (held.revision % snapshotEvery === 0 || copiesDue(held.weightSinceCopy) > due)
      yield* work.tx.tell(job.care, { id: freshId('j'), what: 'save a snapshot', about: row.id, seconds: 0 })
  }
  return change
})
