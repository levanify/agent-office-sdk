import { isRefusal, refuse, type Refusal, type Role } from '@office/core'
import { notThere, rankOf } from '../access/roles.ts'
import { freshen } from '../artifacts/save.ts'
import { artifact } from '../store/artifact.ts'
import { export_ } from '../store/export.ts'
import { request } from '../store/request.ts'
import { upload } from '../store/upload.ts'
import { freshId, printOf } from '../store/together/transaction.ts'
import type { Desk } from './handler.ts'
import { openerFor, unlessShut } from './perform.ts'

export interface SnapshotSent { readonly bytes: Uint8Array; readonly revision: number; readonly title: string; readonly role: Role; readonly generation: string }
export interface FileSent { readonly bytes: Uint8Array; readonly name: string; readonly type: string }
const ended = (): Refusal => refuse('not_found', 'This address was used already, or it has ended. Ask for a new one')
const orEnded = <T>(answer: T | Refusal): T | Refusal => (isRefusal(answer) && answer.refused === 'no_session' ? ended() : answer)

export function snapshotOf(desk: Desk, key: string, id: string): Promise<SnapshotSent | Refusal> {
  return unlessShut(() => desk.keeper.work(openerFor(desk, key), [{ artifact: id, branch: 'main', how: 'look' }], async (work): Promise<SnapshotSent | Refusal> => {
    const opened = work.file(id), { who } = work.asking
    if (isRefusal(opened)) return opened
    const { role, row, held } = opened
    if (role === undefined || who === undefined || who.resource !== '') return notThere()
    if (row.gone) return refuse('deleted', 'This file is in the bin')
    if (!who.only_reads) {
      const its = freshId('q')
      await work.tx.tell(request.add, { id: its })
      await freshen(work, opened, { via: 'system', connection: who.session_id, request: its, changeId: '' })
    }
    return { bytes: held.file.snapshotFor(role), revision: held.revision, title: row.title, role, generation: who.generation }
  }))
}
export async function sizeToArrive(desk: Desk, id: string, key: string): Promise<number | Refusal> {
  return orEnded(await unlessShut(() => desk.database.withAddress(key, async (tx) => {
    const its = await tx.one(upload.byKey, { id, print: printOf(key) })
    return its?.usable === true ? its.size : ended()
  })))
}
export async function takeUpload(desk: Desk, id: string, key: string, bytes: Uint8Array): Promise<true | Refusal> {
  const { files } = desk.keeper.world, saved: { readonly organisation: string; readonly path: string }[] = []
  const answer = orEnded(await unlessShut(() => desk.database.withAddress(key, async (tx, who): Promise<true | Refusal> => {
    const its = await tx.one(upload.byKey, { id, print: printOf(key) })
    if (its?.usable !== true) return ended()
    if (its.size !== bytes.length) return refuse('invalid', `This file has ${bytes.length} bytes, and ${its.size} were announced`)
    const path = await files.put(who.organisation_id, 'uploads', bytes)
    saved.push({ organisation: who.organisation_id, path })
    await tx.tell(upload.arrived, { id, path })
    return true
  })).catch(async (error: unknown) => {
    for (const { organisation, path } of saved) await files.remove(organisation, path)
    throw error
  }))
  return answer
}
export async function giveExport(desk: Desk, id: string, key: string): Promise<FileSent | Refusal> {
  return orEnded(await unlessShut(() => desk.database.withAddress(key, async (tx, who): Promise<FileSent | Refusal> => {
    const its = await tx.one(export_.byKey, { id, print: printOf(key) })
    if (its?.usable !== true) return ended()
    const file = await tx.one(artifact.one, { id: its.artifact_id })
    if (file === undefined || file.gone || (file.role ?? 0) < Math.min(its.role, rankOf('editor'))) return notThere()
    if (await tx.tell(export_.used, { id }) !== 1) return ended()
    return { bytes: await desk.keeper.world.files.get(who.organisation_id, its.path), name: its.name, type: its.type }
  })))
}
