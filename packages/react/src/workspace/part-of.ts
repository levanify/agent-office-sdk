import { Effect } from 'effect'
import { oldPage } from '../connection/failure.ts'
import type { Work } from '../connection/page-runner.ts'

export const together = { concurrency: 'unbounded' } as const
export const partOf = <T>(load: () => Promise<T>): Work<T> => Effect.tryPromise({ try: load, catch: oldPage })
