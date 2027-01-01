import type { DatabaseTrouble } from '../store/db/trouble.ts'
import type { Trouble, WorkTrouble } from '../artifacts/trouble.ts'
import { Effect, Result } from 'effect'
import { readAs, isRefusal, PersonId, refuse, type Refusal, type Role } from '@office/core'
import { notThere, roleFrom } from '../access/roles.ts'
import { restOf, stillStands } from '../access/still-stands.ts'
import { paperOf } from '../artifacts/paper.ts'
import { asOfToday } from '../artifacts/save.ts'
import { sourceFor } from '../artifacts/source-files.ts'
import { export_ } from '../store/export.ts'
import { request } from '../store/request.ts'
import { upload } from '../store/upload.ts'
import { freshId, printOf, type Entered } from '../store/together/transaction.ts'
import type { Desk } from './handler.ts'
import { unlessShut } from '../access/why-shut.ts'
import { openerFor } from './perform.ts'

export interface SnapshotSent {
  readonly bytes: Uint8Array
  readonly revision: number
  readonly title: string
  readonly role: Role
  readonly generation: string
  readonly signed: boolean
  readonly ownerControls: boolean
  readonly uploaded: boolean
}
export interface FileSent {
  readonly bytes: Uint8Array
  readonly name: string
  readonly type: string
}
const ended = (): Refusal => refuse('not_found', 'This address was used already, or it has ended. Ask for a new one')
const orEnded = <T>(answer: T | Refusal): T | Refusal =>
  isRefusal(answer) && (answer.refused === 'no_session' || answer.refused === 'closed') ? ended() : answer

export function snapshotOf(desk: Desk, key: string, id: string): Effect.Effect<SnapshotSent | Refusal, WorkTrouble> {
  return unlessShut(() =>
    desk.keeper.work(openerFor(desk, key), [], (work): Effect.Effect<SnapshotSent | Refusal, Trouble> =>
      Effect.gen(function* () {
        const { who } = work.asking,
          its = freshId('q')
        if (who === undefined) return notThere()
        if (!who.only_reads) yield* work.tx.tell(request.add, { id: its })
        const about = yield* who.only_reads
          ? work.about(id)
          : asOfToday(work, id, 'main', { via: 'system', connection: who.session_id, request: its, changeId: '' })
        if (isRefusal(about)) return about
        const { role, row } = about
        if (role === undefined) return notThere()
        if (row.gone) return refuse('deleted', 'This file is in the bin')
        const hasControls = role === 'owner' && about.type.edits.some((edit) => edit.role === 'owner')
        const ownerControls = hasControls && who.kind === 'web' && !who.only_reads
        const projection = hasControls && !ownerControls ? 'editor' : role
        const editingAs = who.only_reads ? undefined : Result.getOrUndefined(readAs(PersonId, who.person_id))
        const sent = yield* work.apart('send', projection, () =>
          Effect.gen(function* () {
            const of = yield* paperOf(work, about)
            return { takes: { of, role: projection, editingAs }, revision: of.revision }
          }),
        )
        return isRefusal(sent)
          ? sent
          : {
              ownerControls,
              bytes: sent.made,
              revision: sent.revision,
              title: row.title,
              role,
              generation: who.generation,
              signed: row.signature === 'holds',
              uploaded: row.uploaded,
            }
      }),
    ),
  )
}
export interface SourceSent {
  readonly name: string
  readonly type: string
  readonly pages: number | null
  readonly bytes: Uint8Array
}
export function giveSource(desk: Desk, key: string, id: string): Effect.Effect<SourceSent | Refusal, WorkTrouble> {
  return unlessShut(() =>
    desk.keeper.work(openerFor(desk, key), [], (work): Effect.Effect<SourceSent | Refusal, Trouble> =>
      Effect.gen(function* () {
        const { organisation } = work.asking,
          its = yield* sourceFor(work, id)
        return its === undefined || isRefusal(its)
          ? (its ?? notThere())
          : {
              name: its.name,
              type: its.type,
              pages: its.pages,
              bytes: yield* work.world.files.get(organisation, its.path),
            }
      }),
    ),
  )
}
const mayArrive = (
  {
    keeper: {
      world: { right },
    },
  }: Desk,
  who: Entered,
): Refusal | undefined => right.refusal(right.arrival(), who)
export const sizeToArrive = Effect.fn('sizeToArrive')(function* (
  desk: Desk,
  id: string,
  key: string,
): Effect.fn.Return<number | Refusal, WorkTrouble> {
  return orEnded(
    yield* unlessShut(() =>
      desk.database.withAddress(key, (tx, who) =>
        Effect.gen(function* () {
          const its = yield* tx.one(upload.byKey, { id, print: printOf(key) })
          return its?.usable === true ? (mayArrive(desk, who) ?? its.size) : ended()
        }),
      ),
    ),
  )
})
export const takeUpload = Effect.fn('takeUpload')(function* (
  desk: Desk,
  id: string,
  key: string,
  bytes: Uint8Array,
): Effect.fn.Return<true | Refusal, WorkTrouble> {
  return orEnded(
    yield* unlessShut(() =>
      desk.database.withAddress(key, (tx, who): Effect.Effect<true | Refusal, DatabaseTrouble> =>
        Effect.gen(function* () {
          const its = yield* tx.one(upload.byKey, { id, print: printOf(key) })
          if (its?.usable !== true) return ended()
          const no = mayArrive(desk, who)
          if (no !== undefined) return no
          if (its.size !== bytes.length)
            return refuse('invalid', `This file has ${bytes.length} bytes, and ${its.size} were announced`)
          yield* tx.tell(upload.arrived, {
            id,
            path: yield* desk.keeper.world.files.put(who.organisation_id, 'uploads', bytes),
          })
          return true
        }),
      ),
    ),
  )
})
export const giveExport = (desk: Desk, id: string, key: string): Effect.Effect<FileSent | Refusal, WorkTrouble> =>
  exportAt(desk, id, key, 'take')
export interface ExportSent extends FileSent {
  readonly organisation: string
}
export const exportAt = Effect.fn('exportAt')(function* (
  desk: Desk,
  id: string,
  key: string,
  how: 'look' | 'take',
): Effect.fn.Return<ExportSent | Refusal, WorkTrouble> {
  return orEnded(
    yield* unlessShut(() =>
      desk.database.withAddress(key, (tx, who): Effect.Effect<ExportSent | Refusal, DatabaseTrouble> =>
        Effect.gen(function* () {
          const its = yield* tx.one(export_.byKey, { id, print: printOf(key) })
          if (its?.usable !== true) return ended()
          if (
            !(yield* stillStands(tx, [
              restOf({
                row: { id: its.artifact_id },
                role: roleFrom(its.role),
                draft: its.draft_id === null ? undefined : { draft_id: its.draft_id },
              }),
            ]))
          )
            return notThere()
          if (how === 'take' && (yield* tx.tell(export_.used, { id })) !== 1) return ended()
          return {
            bytes: yield* desk.keeper.world.files.get(who.organisation_id, its.path),
            name: its.name,
            type: its.type,
            organisation: who.organisation_id,
          }
        }),
      ),
    ),
  )
})
