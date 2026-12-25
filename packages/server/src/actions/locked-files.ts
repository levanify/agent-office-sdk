import { isRefusal, refuse, type Refusal } from '@office/core'
import { isLocked, takesPassword } from '@office/draw'
import { notThere } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import { upload, type UploadRow } from '../store/upload.ts'
import type { Desk } from './handler.ts'
import { exportAt, type FileSent } from './moving-files.ts'
import { unlessShut } from '../access/why-shut.ts'
import { openerFor } from './perform.ts'

export const pageForUpload = (origin: string, id: string): string => `${origin}/uploads/${id}/password`
export const addressesOf = (
  origin: string,
  { id, key, name }: { readonly id: string; readonly key: string; readonly name: string },
): { readonly url: string; readonly protectUrl?: string } => ({
  url: `${origin}/v1/downloads/${id}?key=${key}`,
  ...(takesPassword(name) ? { protectUrl: `${origin}/downloads/${id}/password?key=${key}` } : {}),
})
export function orAsksPassword<T>(answer: T | Refusal, origin: string, id: string | undefined): T | Refusal {
  return isRefusal(answer) && answer.refused === 'password_needed' && id !== undefined
    ? refuse(
        'password_needed',
        `This file is locked with a password. The person who sent it can enter the password at ${pageForUpload(origin, id)}. Then send the same again. Never ask for the password in a chat`,
      )
    : answer
}
async function ownUpload(work: Work, id: string): Promise<(UploadRow & { readonly path: string }) | Refusal> {
  const { who } = work.asking,
    { right } = work.world
  if (who === undefined || who.kind !== 'web' || who.only_reads) return notThere()
  const no = right.refusal(right.arrival(), who)
  if (no !== undefined) return no
  const its = await work.tx.one(upload.one, { id })
  if (its === undefined) return notThere()
  return its.path === null
    ? refuse('invalid', 'This file has not arrived yet. Send it to the address from upload first')
    : { ...its, path: its.path }
}
export const nameOfUpload = (desk: Desk, key: string, id: string): Promise<string | Refusal> =>
  unlessShut(() =>
    desk.keeper.work(openerFor(desk, key), [], async (work) => {
      const its = await ownUpload(work, id)
      return isRefusal(its) ? its : its.name
    }),
  )
type MayTry = () => Refusal | undefined
export async function openUpload(
  desk: Desk,
  key: string,
  id: string,
  password: string,
  mayTry: MayTry,
): Promise<true | Refusal> {
  const name = await nameOfUpload(desk, key, id),
    no = isRefusal(name) ? name : mayTry()
  if (no !== undefined) return no
  return unlessShut(() =>
    desk.keeper.work(openerFor(desk, key), [], async (work): Promise<true | Refusal> => {
      const its = await ownUpload(work, id)
      if (isRefusal(its)) return its
      const { files } = work.world,
        { organisation } = work.asking,
        { name, path } = its,
        bytes = await files.get(organisation, path)
      if (!isLocked(bytes)) return true
      const opened = await work.apart('password', id, () =>
        Promise.resolve({ takes: { purpose: 'open', bytes, name, password }, revision: 0 }),
      )
      if (isRefusal(opened)) return opened
      const open = await files.put(organisation, 'uploads', opened.made)
      await work.tx.tell(upload.opened, { id, path: open, size: opened.made.length, locked: path })
      return true
    }),
  )
}
export async function giveLocked(
  desk: Desk,
  id: string,
  key: string,
  password: string,
  mayTry: MayTry,
): Promise<FileSent | Refusal> {
  const ready = await exportAt(desk, id, key, 'look')
  if (isRefusal(ready)) return ready
  const no = mayTry()
  if (no !== undefined) return no
  const { bytes, name, organisation } = ready,
    locked = await desk.keeper.world.workshop.run('password', { purpose: 'save', bytes, name, password }, [
      organisation,
    ])
  if (isRefusal(locked)) return locked
  const taken = await exportAt(desk, id, key, 'take')
  return isRefusal(taken) ? taken : { ...taken, bytes: locked }
}
