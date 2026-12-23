import type { Calls } from './calls.ts'
import { failureFrom, unreadable } from './failure.ts'

export type AskToOpen = (open: (password: string) => Promise<void>) => Promise<boolean>
export interface LockedCopy {
  readonly name: string
  readonly file: Blob
}

const openUpload = async (calls: Calls, id: string, password: string): Promise<void> => {
  await (
    await calls.send({
      method: 'POST',
      path: `/v1/uploads/${encodeURIComponent(id)}/password`,
      body: JSON.stringify({ password }),
    })
  ).bytes()
}
export const orAsksPassword = <T>(
  calls: Calls,
  upload: string,
  make: () => Promise<T>,
  askToOpen: AskToOpen,
): Promise<T | undefined> =>
  make().catch(async (error: unknown) => {
    if (failureFrom(error).reason !== 'password_needed') throw error
    return (await askToOpen((password) => openUpload(calls, upload, password))) ? make() : undefined
  })
export const lockedCopy = async (calls: Calls, url: string, password: string): Promise<LockedCopy> => {
  const answer = await calls.send({
      method: 'POST',
      path: url.replace('?', '/password?'),
      body: JSON.stringify({ password }),
    }),
    name = /filename\*=UTF-8''([^;]+)/.exec(answer.header('content-disposition') ?? '')?.[1]
  if (name === undefined) throw unreadable()
  return { name: decodeURIComponent(name), file: new Blob([new Uint8Array(await answer.bytes())]) }
}
