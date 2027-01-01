import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import {
  actions,
  atLeast,
  frozen,
  isRefusal,
  refuse,
  standing,
  type Change,
  type ChangeId,
  type Recorded,
  type Refusal,
  type Role,
  type Touch,
} from '@office/core'
import { movingThings } from '../access/location.ts'
import { needs, notThere } from '../access/roles.ts'
import { restOf } from '../access/still-stands.ts'
import { NeedsDraft, type Opened, type Work } from '../artifacts/keeper.ts'
import { guardFor, save, someoneElse, someoneHolds } from '../artifacts/save.ts'
import { approval } from '../store/approval.ts'
import { change as changes } from '../store/change.ts'
import { folderChange, type FolderChangeRow } from '../store/folder-change.ts'
import { principalFor } from '../artifacts/edit-principal.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { request } from '../store/request.ts'
import type { Rest } from '../store/sent.ts'
import { folders } from '../store/together/folders.ts'
import { askWhoMaySee } from './back-from-bin.ts'
import { freshId } from '../store/together/transaction.ts'
import { addressToReview } from './address.ts'
import { confirmNumbers, endsSignature, placedLinks } from './confirm.ts'
import { nothingChanged } from './coming-back.ts'
import { authorOf } from './edit.ts'
import { answered, carry, type Answer, type Call, type Carried } from './handler.ts'
import { compared, partsOf } from './reviewing.ts'
import { doneWith, knownBefore, type Moving } from './showing.ts'

interface Input {
  readonly of: readonly string[]
  readonly changeId: string
}
interface InFile {
  readonly id: string
  readonly file: string
  readonly revision: number
}
interface InFolder {
  readonly id: string
  readonly workspace: string
  readonly revision: number
  readonly made: readonly string[]
}
interface Undoing {
  readonly id: string
  readonly revision: number
  readonly undoes: readonly string[]
}

const madeBy = ({ before, after }: FolderChangeRow): readonly string[] =>
  after
    .filter((x) => x.kind === 'artifact' && !x.gone && before.find((b) => b.id === x.id)?.gone !== false)
    .map((x) => x.id)
const inFolder = (c: FolderChangeRow): InFolder => ({
  id: c.id,
  workspace: c.workspace_id,
  revision: c.revision,
  made: madeBy(c),
})
const undoneAlready = Effect.fn('undoneAlready')(function* (
  ids: readonly string[],
  undoing: (ids: readonly string[]) => Effect.Effect<readonly Undoing[], Trouble>,
): Effect.fn.Return<ReadonlySet<string>, Trouble> {
  const all = new Map<string, Undoing>(),
    undone = new Set<string>()
  let asked = ids
  while (asked.length > 0) {
    const found = (yield* undoing(asked)).filter((u) => !all.has(u.id))
    for (const u of found) all.set(u.id, u)
    asked = found.map((u) => u.id)
  }
  for (const latest of [...all.values()].sort((a, b) => b.revision - a.revision))
    if (!undone.has(latest.id)) for (const id of latest.undoes) undone.add(id)
  return new Set(ids.filter((id) => undone.has(id)))
})
const mayOpenAll = Effect.fn('mayOpenAll')(function* (
  work: Work,
  files: readonly string[],
): Effect.fn.Return<boolean, Trouble> {
  for (const file of new Set(files)) if (isRefusal(yield* work.about(file))) return false
  return true
})
const gather = Effect.fn('gather')(function* (
  work: Work,
  call: Call,
  of: readonly string[],
): Effect.fn.Return<{ readonly files: readonly InFile[]; readonly folders: readonly InFolder[] } | Refusal, Trouble> {
  const undone = (
    files: readonly { readonly id: string }[],
    inside: readonly FolderChangeRow[],
  ): Effect.Effect<ReadonlySet<string>, Trouble> =>
    Effect.gen(function* () {
      return new Set([
        ...(yield* undoneAlready(
          files.map((f) => f.id),
          (ids) => work.tx.all(changes.undoing, { ids }),
        )),
        ...(yield* undoneAlready(
          inside.map((f) => f.id),
          (ids) => work.tx.all(folderChange.undoing, { ids }),
        )),
      ])
    })
  const [whole] = of.filter((id) => id.startsWith('q_'))
  if (whole !== undefined) {
    if (of.length > 1) return refuse('invalid', 'Name one request, or several changes')
    const isMine = (yield* work.tx.tell(request.close, { id: whole })) === 1,
      found = yield* work.tx.all(changes.ofRequest, { request: whole }),
      inside = yield* work.tx.all(folderChange.ofRequest, { request: whole })
    if (!isMine && found.length + inside.length === 0) return notThere()
    if (
      inside.some((c) => !c.open) ||
      !(yield* mayOpenAll(
        work,
        found.map((f) => f.artifact_id),
      ))
    )
      return isMine
        ? refuse(
            'not_allowed',
            'This request also changed something that you may not open any more, so nothing was taken back. Name single changes instead',
          )
        : notThere()
    if (isMine) yield* work.tx.tell(approval.withdraw, { request: whole, except: call.approved?.id ?? null })
    const gone = yield* undone(found, inside)
    return {
      files: found.filter((f) => !gone.has(f.id)).map((f) => ({ id: f.id, file: f.artifact_id, revision: f.revision })),
      folders: inside.filter((f) => !gone.has(f.id)).map(inFolder),
    }
  }
  const files = yield* work.tx.all(changes.find, { ids: of }),
    fileOf = new Map(files.map((f) => [f.id, f.artifact_id])),
    inside = (yield* work.tx.all(folderChange.find, { ids: of })).filter((c) => c.open),
    known = new Set([...files, ...inside].map((c) => c.id))
  if (of.some((id) => id.startsWith('k_')))
    return refuse('unsupported', 'This changed who has access. Use share to change it back')
  if (of.some((id) => id.startsWith('d_')))
    return refuse(
      'unsupported',
      'This was a choice in the review of a draft. Until the merge, a person can choose anew. After it, take back the merge',
    )
  const mayOpen = yield* mayOpenAll(
    work,
    of.filter((id) => fileOf.has(id) || (!known.has(id) && id !== nothingChanged)).map((id) => fileOf.get(id) ?? id),
  )
  if (!mayOpen) return notThere()
  if (files.some((f) => f.branch !== 'main'))
    return refuse('invalid', 'This change is in a draft. Edit the draft, or close it with merge')
  const [again] = yield* undone(files, inside)
  if (again !== undefined) return refuse('invalid', `${again} was taken back already`)
  return {
    files: files.map((f) => ({ id: f.id, file: f.artifact_id, revision: f.revision })),
    folders: inside.map(inFolder),
  }
})
const roleFor = Effect.fn('roleFor')(function* (
  work: Work,
  opened: Opened,
  change: Change,
): Effect.fn.Return<Role, Trouble> {
  const asked = new Set<string>(change.undoes),
    first = [change]
  for (let next = change.undoes; next.length > 0;) {
    const more: ChangeId[] = []
    for (const before of yield* work.tx.all(changes.find, { ids: next })) {
      yield* work.reach(opened.held, before.revision - 1)
      const its = opened.held.changeAt(before.revision)
      if (its === undefined) return 'editor'
      first.push(its)
      for (const id of its.undoes)
        if (!asked.has(id)) {
          asked.add(id)
          more.push(id)
        }
    }
    next = more
  }
  const needed = first
    .filter((c) => c.undoes.length === 0)
    .flatMap((c) => c.recorded.edits.map((e) => opened.type.edits.find((x) => x.name === e.edit)?.role ?? 'editor'))
  return needed.reduce<Role>((most, role) => (atLeast(most, role) ? most : role), 'commenter')
})
const exactly = (change: Change): Recorded =>
  frozen({
    edits: change.recorded.undo,
    undo: change.recorded.edits,
    touched: change.recorded.touched,
    results: change.recorded.resultsBefore,
    resultsBefore: change.recorded.results,
    moved: change.recorded.moved,
  })

const takeBack = Effect.fn('takeBack')(function* (
  work: Work,
  call: Call,
  asked: InFile,
  with_: ReadonlySet<string>,
  inRequest: string,
): Effect.fn.Return<Change | Refusal | undefined, Trouble> {
  const opened = yield* work.file(asked.file, 'main', 'save')
  if (isRefusal(opened)) return opened
  const { held, role, row } = opened
  if (role === undefined) return notThere()
  if (row.gone) return refuse('deleted', `"${row.title}" is in the bin. Use restore to bring it back first`)
  yield* work.reach(held, asked.revision - 1)
  const change = held.changeAt(asked.revision)
  if (change === undefined) return notThere()
  if (change.recorded.edits.length === 0) return undefined
  const its = yield* roleFor(work, opened, change),
    required: Role = its === 'commenter' && change.by !== call.who.person_id ? 'editor' : its
  const actor = yield* principalFor(work, role, call.via, required === 'owner')
  if (isRefusal(actor)) return actor
  const permission = needs(role, required)
  if (permission !== undefined) return permission
  const judge = (touches: readonly Touch[]): Refusal | undefined =>
      someoneHolds(held, touches, call.connection) ??
      someoneElse(held, touches, asked.revision, (c) => with_.has(c.id)),
    guard = { ...actor, ...guardFor(opened, role, judge, required) }
  return yield* save(work, opened, {
    author: { ...authorOf(call), request: inRequest, changeId: `${call.changeId}/${asked.id}` },
    says: `Took back: ${change.says}`,
    undoes: [change.id],
    judge,
    principal: guard.principal,
    makesAgain: required === 'owner',
    endsSignature: endsSignature(call),
    make: (its2, _context, settle) => {
      if (
        required === 'owner' ||
        its2.file.restrictions() !== undefined ||
        standing(its2.after(asked.revision)).length > 0
      )
        return its2.file.accept(change.recorded.undo, settle, guard, 'undo', [change.recorded.resultsBefore])
      for (const e of change.recorded.undo) {
        const no = guard.allow?.(change.recorded.touched, e.edit, 0)
        if (no !== undefined) return no
      }
      const back = exactly(change)
      its2.file.replay(back)
      return back
    },
  })
})
const nothingToTakeBack = (): Refusal =>
  refuse('invalid', 'There is nothing to take back. It was taken back already, or it changed nothing')
const becomesDraft: ReadonlySet<string> = new Set(['changed_since', 'deleted', 'invalid', 'unsupported'])
const reviewed = Effect.fn('reviewed')(function* (
  work: Work,
  call: Call,
  input: Input,
  why: Refusal,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  const all = yield* gather(work, call, input.of),
    id = work.newDraft
  if (isRefusal(all)) return all
  const byFile = Map.groupBy(all.files, (f) => f.file)
  yield* work.needed([...byFile.keys()].map((artifact) => ({ artifact, branch: 'main', how: 'save' })))
  for (const file of byFile.keys()) {
    const its = yield* work.file(file, 'main', 'save')
    if (isRefusal(its) || needs(its.role, 'editor') !== undefined) return why
  }
  yield* work.tx.tell(draft.add, { id, request: call.request, why: 'Took back what others have changed since' })
  for (const [file, undone] of byFile) {
    const main = yield* work.file(file, 'main', 'save'),
      latest = [...undone].sort((a, b) => b.revision - a.revision)
    if (isRefusal(main)) return main
    yield* work.reach(main.held, Math.min(...undone.map((u) => u.revision)) - 1)
    yield* work.tx.tell(draftFile.add, { draft: id, artifact: file, began: latest[0]?.revision ?? main.held.revision })
    const branch = yield* work.openNew(file, id)
    if (isRefusal(branch)) return branch
    for (const { id: which, revision } of latest) {
      const change = main.held.changeAt(revision)
      if (change === undefined) return notThere()
      const made = yield* save(work, branch, {
        author: { ...authorOf(call), changeId: `${call.changeId}/${which}` },
        says: `Took back: ${change.says}`,
        undoes: [change.id],
        judge: undefined,
        endsSignature: endsSignature(call),
        make: (held, _context, settle) =>
          held.file.accept(change.recorded.undo, settle, {}, 'undo', [change.recorded.resultsBefore]),
      })
      if (isRefusal(made)) return why
    }
  }
  const its = yield* work.tx.one(draft.one, { id }),
    parts = its === undefined ? notThere() : yield* partsOf(work, its),
    files = [...byFile.keys()],
    [first] = files
  if (its === undefined || isRefusal(parts) || first === undefined) return why
  const review = yield* compared(work, call, its, parts.parts)
  if (isRefusal(review)) return review
  return (
    (yield* review.toReview()) ??
    answered(
      { status: 'needs_review', reviewUrl: addressToReview(call.desk.origin, first, id) },
      files.map((file) => ({ id: file, draft: id, role: 'editor' })),
    )
  )
})
export const undo = (): Carried =>
  carry(actions.undo, {
    closes: ({ of }) => (of.length === 1 && of[0]?.startsWith('q_') === true ? of[0] : undefined),
    before: ({ hearWhoIsThere }, key) => Effect.as(hearWhoIsThere(key), undefined),
    run: (work, call, input: Input) =>
      Effect.gen(function* () {
        if (input.of.every((id) => id === nothingChanged))
          return refuse('invalid', 'Nothing was changed, so there is nothing to take back')
        const all = yield* gather(work, call, input.of)
        if (isRefusal(all)) return all
        if (all.files.length + all.folders.length === 0) return nothingToTakeBack()
        const made = all.folders.flatMap((f) => f.made),
          byFile = Map.groupBy(
            [...all.files].sort((a, b) => (a.file < b.file ? -1 : a.file > b.file ? 1 : b.revision - a.revision)),
            (f) => f.file,
          ),
          titles: string[] = [],
          rests: Rest[] = []
        yield* work.needed([...byFile.keys(), ...made].map((artifact) => ({ artifact, branch: 'main', how: 'save' })))
        for (const id of made) {
          const its = yield* work.file(id, 'main', 'save')
          if (isRefusal(its)) return its
          titles.push(its.row.title)
          rests.push(restOf(its))
        }
        if (titles.length > 0)
          call.confirmations.ask({
            says: 'Move these files to the bin, where they stay for 30 days',
            items: titles.map((name) => ({ name, detail: 'It was made by what is taken back' })),
            belongsTo: input.of,
            rests,
          })
        const inRequest = freshId('q'),
          with_ = new Set(all.files.map((f) => f.id)),
          done: string[] = [],
          moving: Moving[] = []
        yield* work.tx.tell(request.addClosed, { id: inRequest })
        for (const [file, its] of byFile) {
          const opened = yield* work.file(file, 'main', 'save')
          if (isRefusal(opened)) return opened
          const before = yield* placedLinks(work, opened),
            had = yield* knownBefore(work, call, opened),
            changed: Change[] = []
          for (const f of its) {
            const change = yield* takeBack(work, call, f, with_, inRequest)
            if (change === undefined) continue
            if (isRefusal(change)) {
              if (all.folders.length === 0 && becomesDraft.has(change.refused))
                return yield* new NeedsDraft({ refusal: change })
              return change
            }
            done.push(change.id)
            changed.push(change)
          }
          const shut = yield* confirmNumbers(work, call, opened, before)
          if (shut !== undefined) return shut
          if (changed.length > 0) moving.push({ opened, changes: changed, had })
        }
        for (const [workspace, its] of [...Map.groupBy(all.folders, (f) => f.workspace)].sort(([a], [b]) =>
          a < b ? -1 : 1,
        )) {
          const change = freshId('h'),
            moved = yield* movingThings(() =>
              work.tx.one(folders.undo, { workspace, which: its.map((f) => f.revision), change, request: inRequest }),
            )
          if (isRefusal(moved)) return moved
          const no = yield* askWhoMaySee(work, call, workspace, change)
          if (no !== undefined) return no
          done.push(change)
          work.later(() => {
            call.desk.folderChanged(call.who.organisation_id, workspace)
          })
        }
        if (done.length === 0) return nothingToTakeBack()
        const revision = byFile.size === 1 && all.folders.length === 0 ? moving[0]?.opened.held.revision : undefined
        return yield* doneWith(work, moving, {
          status: 'done',
          change: done.length === 1 ? (done[0] ?? inRequest) : inRequest,
          ...(revision === undefined ? {} : { revision }),
        })
      }),
    asDraft: reviewed,
  })
