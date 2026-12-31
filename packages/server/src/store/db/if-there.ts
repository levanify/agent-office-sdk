import { Effect } from 'effect'
import { onDisk } from './trouble.ts'

export const isMissing = (error: unknown): boolean =>
  typeof error === 'object' && error !== null && 'code' in error && error.code === 'ENOENT'
export const ifThere = <T>(ask: () => Promise<T>): Effect.Effect<T | undefined> =>
  Effect.catchTag(onDisk(ask), 'DiskRefused', ({ cause }) => (isMissing(cause) ? Effect.undefined : Effect.die(cause)))
