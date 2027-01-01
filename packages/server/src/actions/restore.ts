import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { actions, isRefusal, refuse, type Refusal, type Touch } from '@office/core'
import { movingThings } from '../access/location.ts'
import { needs, notThere } from '../access/roles.ts'
import { checkedEditor } from '../artifacts/edit-principal.ts'
import { save, someoneHolds } from '../artifacts/save.ts'
import type { HeldFile } from '../artifacts/held.ts'
import type { Work } from '../artifacts/keeper.ts'
import { pastUpTo, wayBack } from '../artifacts/way-back.ts'
import { folder } from '../store/folder.ts'
import { folders } from '../store/together/folders.ts'
import { freshId } from '../store/together/transaction.ts'
import { askWhoMaySee } from './back-from-bin.ts'
import { confirmNumbers, endsSignature, placedLinks } from './confirm.ts'
import { authorOf } from './edit.ts'
import { answered, carry, type Call, type Carried } from './handler.ts'
import { doneWith, knownBefore } from './showing.ts'

interface Input {
  readonly id: string
  readonly revision?: number | undefined
  readonly baseRevision: number
  readonly changeId: string
}
const outOfBin = Effect.fn('outOfBin')(function* (work: Work, call: Call, workspace: string, id: string) {
  const change = freshId('h'),
    done = yield* movingThings(() => work.tx.one(folders.restore, { workspace, id, change, request: call.request }))
  if (isRefusal(done)) return done
  const no = yield* askWhoMaySee(work, call, workspace, change)
  if (no !== undefined) return no
  work.later(() => {
    call.desk.folderChanged(call.who.organisation_id, workspace)
  })
  const body = { status: 'done', change }
  return answered(body, [])
})
const fewSince = 50
const isAsSeen = Effect.fn('isAsSeen')(function* (
  work: Work,
  held: HeldFile,
  seen: number,
): Effect.fn.Return<boolean, Trouble> {
  if (seen > held.revision || held.revision - seen > fewSince) return false
  yield* work.reach(held, seen)
  return held.after(seen).every((c) => c.recorded.edits.length === 0)
})
export const restore = (): Carried =>
  carry(actions.restore, {
    wants: (input: Input) =>
      input.id.startsWith('a_') && input.revision !== undefined
        ? [{ artifact: input.id, branch: 'main', how: 'save' as const }]
        : [],
    before: ({ hearWhoIsThere }, key) => Effect.as(hearWhoIsThere(key), undefined),
    run: (work, call, input) =>
      Effect.gen(function* () {
        if (input.id.startsWith('f_')) {
          const its = yield* work.tx.one(folder.one, { id: input.id })
          return its === undefined
            ? notThere()
            : its.gone
              ? yield* outOfBin(work, call, its.workspace_id, its.id)
              : refuse('invalid', 'This folder is not in the bin')
        }
        const to = input.revision
        if (to === undefined) {
          const about = yield* work.about(input.id)
          if (isRefusal(about)) return about
          return about.row.gone
            ? yield* outOfBin(work, call, about.row.workspace_id, about.row.id)
            : (needs(about.role, 'editor') ??
                refuse('invalid', 'This file is not in the bin. Name the "revision" to go back to'))
        }
        const opened = yield* work.file(input.id, 'main', 'save')
        if (isRefusal(opened)) return opened
        const { row, held, role } = opened
        if (row.gone) return refuse('deleted', 'Bring the file back from the bin first, without "revision"')
        const no = needs(role, 'editor')
        if (no !== undefined || role === undefined) return no ?? notThere()
        if (!(yield* isAsSeen(work, held, input.baseRevision)))
          return refuse('changed_since', `The file is at version ${held.revision} now. Look at what has changed first`)
        if (to >= held.revision)
          return refuse('invalid', `The file is at version ${held.revision}. Name an earlier one`)
        const { past, from } = yield* pastUpTo(work, held, to),
          since = past.slice(to - from),
          before = yield* placedLinks(work, opened),
          had = yield* knownBefore(work, call, opened)
        const canManage = role === 'owner' && call.via === 'web' && opened.type.edits.some((e) => e.role === 'owner')
        const editor = yield* checkedEditor(work, role, call.via, canManage)
        if (isRefusal(editor)) return editor
        const judge = (touches: readonly Touch[]): Refusal | undefined => someoneHolds(held, touches, call.connection)
        const change = yield* save(work, opened, {
          author: authorOf(call),
          says: `Went back to version ${to}`,
          undoes: since.filter((c) => c.recorded.edits.length > 0).map((c) => c.id),
          judge,
          endsSignature: endsSignature(call),
          make: {
            editor,
            edits: yield* wayBack(past, to - from),
            startsFrom: since
              .toReversed()
              .map((c) => c.recorded.resultsBefore)
              .filter((r) => r !== undefined),
          },
        })
        if (isRefusal(change)) return change
        return (
          (yield* confirmNumbers(work, call, opened, before)) ??
          (yield* doneWith(work, [{ opened, changes: [change], had }], {
            status: 'done',
            change: change.id,
            revision: change.revision,
          }))
        )
      }),
  })
