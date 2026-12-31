import { Effect } from 'effect'
import type { Calls } from './calls.ts'
import { unreadable } from './failure.ts'
import type { Work } from './page-runner.ts'

export type AskToOpen = (open: (password: string) => Work) => Work<boolean>
export interface LockedCopy {
  readonly name: string
  readonly file: Blob
}

const openUpload = (calls: Calls, id: string, password: string): Work =>
  Effect.asVoid(
    calls.send({
      method: 'POST',
      path: `/v1/uploads/${encodeURIComponent(id)}/password`,
      body: JSON.stringify({ password }),
    }),
  )
export const orAsksPassword = <T>(
  calls: Calls,
  upload: string,
  make: Work<T>,
  askToOpen: AskToOpen,
): Work<T | undefined> =>
  Effect.catchTag(make, 'Failure', (failure) =>
    failure.reason === 'password_needed'
      ? Effect.flatMap(
          askToOpen((password) => openUpload(calls, upload, password)),
          (isOpen) => (isOpen ? make : Effect.succeed(undefined)),
        )
      : Effect.fail(failure),
  )
export const lockedCopy = (calls: Calls, url: string, password: string): Work<LockedCopy> =>
  Effect.flatMap(
    calls.send({ method: 'POST', path: url.replace('?', '/password?'), body: JSON.stringify({ password }) }),
    ({ header, bytes }) => {
      const name = /filename\*=UTF-8''([^;]+)/.exec(header('content-disposition') ?? '')?.[1]
      return name === undefined
        ? Effect.fail(unreadable())
        : Effect.succeed({ name: decodeURIComponent(name), file: new Blob([new Uint8Array(bytes)]) })
    },
  )
