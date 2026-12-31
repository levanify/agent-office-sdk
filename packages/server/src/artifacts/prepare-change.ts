import { Stopped } from './signals.ts'
import type { Trouble } from '../artifacts/trouble.ts'
import { Effect, Schema } from 'effect'
import {
  isRefusal,
  placeFrom,
  refuse,
  type Attempt,
  type Context,
  type Guard,
  type EditPrincipal,
  type Touch,
  type PictureCutter,
  type LinkedRange,
  type RawEdit,
  type Recorded,
  type Refusal,
  type Role,
  type HalfDone,
  type SettleContext,
  type Unsettled,
  Address,
  ArtifactId,
} from '@office/core'
import { draftFile } from '../store/draft-file.ts'
import { upload } from '../store/upload.ts'
import { sharing } from '../store/together/sharing.ts'
import { freshId, printOfContent } from '../store/together/transaction.ts'
import { limits } from '../access/limits.data.ts'
import { nameOfFile, type HeldFile } from './held.ts'
import { NeedMore, type Opened, type Wanted, type Work } from './keeper.ts'
import { paperOf } from './paper.ts'
import { PicturesCut } from './pictures-cut.ts'
import { trailOf, type Trail } from './trails.ts'
import type { Plan, Judge, Making, GoesBack } from './save.ts'
import { boundPrincipal } from './bound-editor.ts'
import { guardFor } from './change-conflicts.ts'

interface Lacks {
  readonly refused: (why: Refusal) => void
  readonly file: (id: string, branch: string) => void
  readonly upload: (id: string) => void
  readonly allMayEdit?: (id: string) => boolean
  readonly cut?: PictureCutter
  readonly trail?: (source: Opened) => Trail | undefined
}
interface Beside {
  readonly draft: string
  readonly files: ReadonlySet<string>
}
export function contextFor(
  work: Work,
  role: Role | undefined,
  now: string,
  brought: ReadonlyMap<string, Uint8Array | undefined>,
  lacks: Lacks,
  beside: Beside = { draft: 'main', files: new Set() },
): Context {
  const { who } = work.asking
  const opened = (id: string): Opened | undefined => {
    const branch = beside.files.has(id) ? beside.draft : 'main',
      source = work.there(id, branch)
    if (isRefusal(source)) {
      lacks.refused(source)
      return undefined
    }
    if (source === undefined && !work.asked(id, branch)) lacks.file(id, branch)
    return source?.role === undefined ? undefined : source
  }
  return {
    ids: { next: () => freshId('x').slice(2) },
    author: who?.person_id ?? 'Agent Office',
    authorName: who?.person ?? 'Agent Office',
    isOwner: role === 'owner',
    now,
    upload: (id) => {
      if (!brought.has(id)) lacks.upload(id)
      return brought.get(id)
    },
    linked: (id, address, since): LinkedRange | 'gone' | undefined => {
      const source = opened(id),
        trail = source === undefined ? undefined : lacks.trail?.(source)
      if (source === undefined) return undefined
      const at = since === undefined || trail === undefined ? address : trail.follow(placeFrom(address), since),
        value = at === undefined || source.row.gone ? undefined : source.held.file.valueAt(at)
      return value === undefined
        ? 'gone'
        : {
            ...value,
            mark: trail?.asLinked(value.mark) ?? value.mark,
            artifact: Schema.decodeUnknownSync(ArtifactId)(id),
            address: Schema.decodeUnknownSync(Address)(value.at ?? address),
            revision: source.draft?.began_at ?? source.held.revision,
            ...(since !== undefined && trail?.hasMoved(placeFrom(address), since) === true ? { hasMoved: true } : {}),
          }
    },
    source: (id, revision) => {
      const its = opened(id)
      return its?.role === undefined || its.row.gone || its.draft !== undefined || its.held.revision !== revision
        ? undefined
        : { file: its.held.file.shownTo(its.role, lacks.cut), allMayEdit: lacks.allMayEdit ?? (() => false) }
    },
    cut: lacks.cut,
  }
}

const bytesOf = Effect.fn('bytesOf')(function* (
  work: Work,
  id: string,
): Effect.fn.Return<Uint8Array | undefined, Trouble> {
  const path = (yield* work.tx.one(upload.one, { id }))?.path
  return path === null || path === undefined ? undefined : yield* work.world.files.get(work.asking.organisation, path)
})
const numbered = ({ refusal, index }: Attempt): Refusal =>
  index === 0 ? refusal : refuse(refusal.refused, `Edit ${index + 1}: ${refusal.message}`)
const spot = limits.work.onTheSpot
function judged(
  { file }: HeldFile,
  made: Recorded,
  judge: Judge | undefined,
  meant: readonly Touch[] = [],
  principal?: EditPrincipal,
): Recorded | Refusal {
  file.replay(made)
  const no =
    judge?.(made.touched) ??
    (meant.length > 0 && made.edits.length > 0 ? file.checkEffects(meant, principal) : undefined)
  if (no !== undefined) file.takeBack(made)
  return no ?? made
}
function stillAllowed({ file }: HeldFile, made: Recorded, judge: Judge | undefined): Recorded | Refusal {
  const no = judge?.(made.touched)
  if (no !== undefined) file.takeBack(made)
  return no ?? made
}
export const calculated = Effect.fn('calculated')(function* (
  work: Work,
  opened: Opened,
  unsettled: Unsettled,
  settle: SettleContext,
  which: string,
  judge?: Judge,
  principal?: EditPrincipal,
): Effect.fn.Return<Recorded | Refusal, Trouble> {
  const { held } = opened,
    done = yield* work.apart('calculate', which, () =>
      Effect.gen(function* () {
        return {
          takes: {
            of: yield* paperOf(work, opened, held.revision),
            unsettled,
            settle: { ...settle, atMost: limits.work.apart },
          },
          revision: held.revision,
        }
      }),
    )
  return isRefusal(done) ? done : judged(held, done.made.recorded, judge, done.made.meant, principal)
})
function halfDone(work: Work, which: string): HalfDone | Refusal | undefined {
  let sofar: HalfDone | undefined
  for (;;) {
    const next = work.workedOut('calculate', partOf(which, sofar))
    if (next === undefined || isRefusal(next)) return next ?? sofar
    const { edits, undo, touched, results, resultsBefore, moved } = next.made.recorded,
      { meant } = next.made
    sofar = {
      edits,
      undo,
      touched: touched.slice(0, touched.length - meant.length),
      midway: [
        ...(sofar?.midway ?? []),
        { after: results, before: resultsBefore, count: moved, meant, editsBefore: edits.length },
      ],
    }
  }
}
const partOf = (which: string, sofar: HalfDone | undefined): string => `${which} part ${sofar?.midway.length ?? 0}`
const mostHere = 1_000
export const wentBack = Effect.fn('wentBack')(function* (
  work: Work,
  opened: Opened,
  now: string,
  { edits, startsFrom, editor }: GoesBack,
  judge: Judge | undefined,
): Effect.fn.Return<Recorded | Refusal, Trouble> {
  const { held, row } = opened,
    settle = { now, fresh: 'no' } as const,
    guard = { ...guardFor(opened, editor.role, judge ?? (() => undefined)), principal: boundPrincipal(editor) }
  if (edits.length <= mostHere)
    return yield* made(work, opened, now, {
      judge,
      principal: guard.principal,
      makesAgain: editor.members !== undefined,
      make: (its, _context, here) => its.file.accept(edits, here, guard, 'undo', startsFrom),
    })
  const done = yield* work.apart('goBack', `${row.id}@${held.revision}/${printOfContent(editor)}`, () =>
    Effect.gen(function* () {
      return {
        takes: {
          editor,
          of: yield* paperOf(work, opened, held.revision),
          edits,
          startsFrom,
          settle: { ...settle, atMost: limits.work.apart },
        },
        revision: held.revision,
      }
    }),
  )
  if (isRefusal(done)) return done
  for (const name of new Set(done.made.edits.map((e) => e.edit))) {
    const no = guard.allow?.([], name, 0)
    if (no !== undefined) return no
  }
  return judged(held, done.made, judge)
})
export const made = Effect.fn('made')(function* (
  work: Work,
  opened: Opened,
  now: string,
  {
    make,
    judge,
    principal,
    makesAgain = false,
  }: Pick<Plan, 'judge' | 'principal' | 'makesAgain'> & { readonly make: Making },
): Effect.fn.Return<Recorded | Refusal, Trouble> {
  const { held, row, role, draft } = opened,
    which = `${row.id}/${held.key.branch}@${held.revision} ${role ?? ''}`,
    there = work.workedOut('calculate', which),
    settle = { now, fresh: 'no' } as const,
    brought = new Map<string, Uint8Array | undefined>(),
    everybody = new Map<string, boolean>(),
    trails = new Map<string, Trail>(),
    pictures = new PicturesCut()
  const result =
    there === undefined
      ? undefined
      : isRefusal(there)
        ? there
        : () => judged(held, there.made.recorded, judge, there.made.meant, principal)
  if (result !== undefined && (isRefusal(result) || !makesAgain)) return isRefusal(result) ? result : result()
  const resumes = halfDone(work, which)
  if (isRefusal(resumes)) return resumes
  const beside =
    draft === undefined
      ? undefined
      : {
          draft: draft.draft_id,
          files: new Set((yield* work.tx.all(draftFile.of, { draft: draft.draft_id })).map((f) => f.artifact_id)),
        }
  for (;;) {
    const files: Wanted[] = [],
      uploads = new Set<string>(),
      asked = new Set<string>(),
      refused: Refusal[] = [],
      followed = new Map<string, Opened>(),
      trail = (source: Opened): Trail | undefined => {
        const name = nameOfFile(source.held.key)
        if (!trails.has(name)) followed.set(name, source)
        return trails.get(name)
      },
      allMayEdit = (id: string): boolean => {
        const known = everybody.get(id)
        if (known === undefined) asked.add(id)
        return known ?? false
      },
      lacks: Lacks = {
        allMayEdit,
        trail,
        cut: pictures.again(),
        refused: (why) => {
          refused.push(why)
        },
        file: (id, branch) => {
          files.push({ artifact: id, branch, how: 'source' })
        },
        upload: (id) => {
          uploads.add(id)
        },
      }
    const tried = make(opened.held, contextFor(work, opened.role, now, brought, lacks, beside), {
      ...settle,
      atMost: spot,
      resumes,
    })
    const isSettled =
      refused.length === 0 && files.length === 0 && uploads.size === 0 && asked.size === 0 && followed.size === 0
    if (isSettled && pictures.isComplete)
      return isRefusal(tried) || !('refusal' in tried)
        ? resumes === undefined || isRefusal(tried)
          ? tried
          : stillAllowed(opened.held, tried, judge)
        : tried.unsettled === undefined
          ? numbered(tried)
          : result === undefined
            ? yield* calculated(
                work,
                opened,
                tried.unsettled,
                settle,
                tried.unsettled.midway === undefined ? which : partOf(which, resumes),
                judge,
                principal,
              )
            : result()
    if (!isRefusal(tried) && !('refusal' in tried)) opened.held.file.takeBack(tried)
    const [refusal] = refused
    if (refusal !== undefined) return yield* new Stopped({ refusal })
    if (files.length > 0) return yield* new NeedMore({ wanted: files })
    const no = isSettled ? yield* pictures.cutNow(work) : undefined
    if (no !== undefined) return no
    for (const id of uploads) brought.set(id, yield* bytesOf(work, id))
    for (const [name, source] of followed) trails.set(name, yield* trailOf(work, source, 0))
    for (const id of asked)
      everybody.set(
        id,
        (yield* work.tx.all(sharing.cannotRead, { artifact: row.id, source: id, role: 3 })).length === 0,
      )
  }
})
export function resolvedAt(
  held: HeldFile,
  base: number,
  edits: readonly RawEdit[],
  context: Context,
  settle: SettleContext,
  actor: Pick<Guard, 'principal'>,
): Pick<Unsettled, 'edits' | 'touched'> | Attempt {
  return held.asOf(base, () => {
    const tried = held.file.request(edits, context, settle, actor)
    if ('refusal' in tried)
      return tried.unsettled?.midway === undefined ? (tried.unsettled ?? tried) : { refusal: tried.refusal, index: 0 }
    held.file.takeBack(tried)
    return tried
  })
}
