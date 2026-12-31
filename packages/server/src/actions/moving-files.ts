import { Result } from 'effect'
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

export function snapshotOf(desk: Desk, key: string, id: string): Promise<SnapshotSent | Refusal> {
  return unlessShut(() =>
    desk.keeper.work(openerFor(desk, key), [], async (work): Promise<SnapshotSent | Refusal> => {
      const { who } = work.asking,
        its = freshId('q')
      if (who === undefined) return notThere()
      if (!who.only_reads) await work.tx.tell(request.add, { id: its })
      const about = await (who.only_reads
        ? work.about(id)
        : asOfToday(work, id, 'main', { via: 'system', connection: who.session_id, request: its, changeId: '' }))
      if (isRefusal(about)) return about
      const { role, row } = about
      if (role === undefined) return notThere()
      if (row.gone) return refuse('deleted', 'This file is in the bin')
      const hasControls = role === 'owner' && about.type.edits.some((edit) => edit.role === 'owner')
      const ownerControls = hasControls && who.kind === 'web' && !who.only_reads
      const projection = hasControls && !ownerControls ? 'editor' : role
      const editingAs = who.only_reads ? undefined : Result.getOrUndefined(readAs(PersonId, who.person_id))
      const sent = await work.apart('send', projection, async () => {
        const of = await paperOf(work, about)
        return { takes: { of, role: projection, editingAs }, revision: of.revision }
      })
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
  )
}
export interface SourceSent {
  readonly name: string
  readonly type: string
  readonly pages: number | null
  readonly bytes: Uint8Array
}
export function giveSource(desk: Desk, key: string, id: string): Promise<SourceSent | Refusal> {
  return unlessShut(() =>
    desk.keeper.work(openerFor(desk, key), [], async (work): Promise<SourceSent | Refusal> => {
      const { organisation } = work.asking,
        its = await sourceFor(work, id)
      return its === undefined || isRefusal(its)
        ? (its ?? notThere())
        : {
            name: its.name,
            type: its.type,
            pages: its.pages,
            bytes: await work.world.files.get(organisation, its.path),
          }
    }),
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
export async function sizeToArrive(desk: Desk, id: string, key: string): Promise<number | Refusal> {
  return orEnded(
    await unlessShut(() =>
      desk.database.withAddress(key, async (tx, who) => {
        const its = await tx.one(upload.byKey, { id, print: printOf(key) })
        return its?.usable === true ? (mayArrive(desk, who) ?? its.size) : ended()
      }),
    ),
  )
}
export async function takeUpload(desk: Desk, id: string, key: string, bytes: Uint8Array): Promise<true | Refusal> {
  return orEnded(
    await unlessShut(() =>
      desk.database.withAddress(key, async (tx, who): Promise<true | Refusal> => {
        const its = await tx.one(upload.byKey, { id, print: printOf(key) })
        if (its?.usable !== true) return ended()
        const no = mayArrive(desk, who)
        if (no !== undefined) return no
        if (its.size !== bytes.length)
          return refuse('invalid', `This file has ${bytes.length} bytes, and ${its.size} were announced`)
        await tx.tell(upload.arrived, {
          id,
          path: await desk.keeper.world.files.put(who.organisation_id, 'uploads', bytes),
        })
        return true
      }),
    ),
  )
}
export const giveExport = (desk: Desk, id: string, key: string): Promise<FileSent | Refusal> =>
  exportAt(desk, id, key, 'take')
export interface ExportSent extends FileSent {
  readonly organisation: string
}
export async function exportAt(
  desk: Desk,
  id: string,
  key: string,
  how: 'look' | 'take',
): Promise<ExportSent | Refusal> {
  return orEnded(
    await unlessShut(() =>
      desk.database.withAddress(key, async (tx, who): Promise<ExportSent | Refusal> => {
        const its = await tx.one(export_.byKey, { id, print: printOf(key) })
        if (its?.usable !== true) return ended()
        if (
          !(await stillStands(tx, [
            restOf({
              row: { id: its.artifact_id },
              role: roleFrom(its.role),
              draft: its.draft_id === null ? undefined : { draft_id: its.draft_id },
            }),
          ]))
        )
          return notThere()
        if (how === 'take' && (await tx.tell(export_.used, { id })) !== 1) return ended()
        return {
          bytes: await desk.keeper.world.files.get(who.organisation_id, its.path),
          name: its.name,
          type: its.type,
          organisation: who.organisation_id,
        }
      }),
    ),
  )
}
