import { Effect } from 'effect'
import { refuse, type Refusal } from '@office/core'
import { closedFrom } from './why-closed.ts'
import { DoorShut } from '../store/together/transaction.ts'

const day = 86_400_000
const tomorrow = 'Agents can go on at 00:00 UTC. People can go on working now'
const untilTomorrow = (now: Date): number => Math.ceil((day - (now.getTime() % day)) / 1_000)
export function whyShut(error: unknown, now: Date): Refusal | undefined {
  if (!(error instanceof DoorShut)) return undefined
  const { reason, names: most } = error,
    closed = closedFrom(most)
  switch (reason) {
    case 'no_session':
      return closed === undefined
        ? refuse('no_session', 'Sign in again. This session has ended')
        : refuse('closed', closed)
    case 'moving':
      return refuse(
        'again',
        'Everything in this organisation is being copied to another server right now. Nothing can be opened or changed until that is done. Try again in a few minutes',
        60,
      )
    case 'files_full':
      return refuse(
        'not_allowed',
        `The plan of this organisation has room for ${most} files outside the bin. Put a file into the bin that nobody needs, or ask an administrator for a larger plan`,
      )
    case 'unsure':
      return refuse('again', 'We could not ask who you are just now. Try again in a minute', 10)
    case 'agents_done':
      return refuse(
        'too_many',
        `The plan of this organisation has ${most} steps of agent work a day, and they are used up. ${tomorrow}`,
        untilTomorrow(now),
      )
    case 'trials_done':
      return refuse(
        'too_many',
        `All trials together have used up the agent work of today. ${tomorrow}. An organisation with a paid plan does not wait for this`,
        untilTomorrow(now),
      )
    default:
      return undefined
  }
}
export const unlessShut = <T, E>(go: () => Effect.Effect<T, E>): Effect.Effect<T | Refusal, E> =>
  Effect.suspend(go).pipe(
    Effect.catch((error): Effect.Effect<Refusal, E> => {
      const shut = whyShut(error, new Date())
      return shut === undefined ? Effect.fail(error) : Effect.succeed(shut)
    }),
  )
