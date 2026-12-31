import { Effect } from 'effect'
import type { Trouble, WorkTrouble } from '../artifacts/trouble.ts'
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
const ownUpload = Effect.fn('ownUpload')(function* (
  work: Work,
  id: string,
): Effect.fn.Return<(UploadRow & { readonly path: string }) | Refusal, Trouble> {
  const { who } = work.asking,
    { right } = work.world
  if (who === undefined || who.kind !== 'web' || who.only_reads) return notThere()
  const no = right.refusal(right.arrival(), who)
  if (no !== undefined) return no
  const its = yield* work.tx.one(upload.one, { id })
  if (its === undefined) return notThere()
  return its.path === null
    ? refuse('invalid', 'This file has not arrived yet. Send it to the address from upload first')
    : { ...its, path: its.path }
})
export const nameOfUpload = (desk: Desk, key: string, id: string): Effect.Effect<string | Refusal, WorkTrouble> =>
  unlessShut(() =>
    desk.keeper.work(openerFor(desk, key), [], (work) =>
      Effect.gen(function* () {
        const its = yield* ownUpload(work, id)
        return isRefusal(its) ? its : its.name
      }),
    ),
  )
type MayTry = () => Refusal | undefined
export const openUpload = Effect.fn('openUpload')(function* (
  desk: Desk,
  key: string,
  id: string,
  password: string,
  mayTry: MayTry,
): Effect.fn.Return<true | Refusal, WorkTrouble> {
  const name = yield* nameOfUpload(desk, key, id),
    no = isRefusal(name) ? name : mayTry()
  if (no !== undefined) return no
  return yield* unlessShut(() =>
    desk.keeper.work(openerFor(desk, key), [], (work): Effect.Effect<true | Refusal, Trouble> =>
      Effect.gen(function* () {
        const its = yield* ownUpload(work, id)
        if (isRefusal(its)) return its
        const { files } = work.world,
          { organisation } = work.asking,
          { name, path } = its,
          bytes = yield* files.get(organisation, path)
        if (!isLocked(bytes)) return true
        const opened = yield* work.apart('password', id, () =>
          Effect.succeed({ takes: { purpose: 'open', bytes, name, password }, revision: 0 }),
        )
        if (isRefusal(opened)) return opened
        const open = yield* files.put(organisation, 'uploads', opened.made)
        yield* work.tx.tell(upload.opened, { id, path: open, size: opened.made.length, locked: path })
        return true
      }),
    ),
  )
})
export const giveLocked = Effect.fn('giveLocked')(function* (
  desk: Desk,
  id: string,
  key: string,
  password: string,
  mayTry: MayTry,
): Effect.fn.Return<FileSent | Refusal, WorkTrouble> {
  const ready = yield* exportAt(desk, id, key, 'look')
  if (isRefusal(ready)) return ready
  const no = mayTry()
  if (no !== undefined) return no
  const { bytes, name, organisation } = ready,
    locked = yield* desk.keeper.world.workshop.run('password', { purpose: 'save', bytes, name, password }, [
      organisation,
    ])
  if (isRefusal(locked)) return locked
  const taken = yield* exportAt(desk, id, key, 'take')
  return isRefusal(taken) ? taken : { ...taken, bytes: locked }
})
