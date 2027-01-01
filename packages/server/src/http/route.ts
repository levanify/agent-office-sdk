import type { AccessFailure } from '@agent-access/client/effect'
import { route, type Ask, type No, type Route } from '@agent-kit/product/effect'
import { Cause, Effect } from 'effect'
import { refuse, type Refusal } from '@office/core'
import type { Trouble } from '../artifacts/trouble.ts'
import { refused } from './answers.ts'
import type { Doors } from './doors.ts'

export type { Ask, Route }
type PageTrouble = Trouble | AccessFailure | No
type Method = 'GET' | 'POST' | 'PUT' | 'PATCH' | 'DELETE' | 'OPTIONS'
export interface Page {
  readonly method: Method | readonly Method[]
  readonly path: `/${string}`
  readonly answer: (ask: Ask) => Effect.Effect<Response, PageTrouble>
}
export const everyMethod: readonly Method[] = ['GET', 'POST', 'PUT', 'PATCH', 'DELETE', 'OPTIONS']
export const get = (path: Page['path'], answer: Page['answer']): Page => ({ method: 'GET', path, answer }),
  post = (path: Page['path'], answer: Page['answer']): Page => ({ method: 'POST', path, answer })
export const nothingHere = (): Response => refused(refuse('not_found', 'There is nothing at this address'))
export const idIn = ({ params }: Ask): string => params['id'] ?? ''

const wentWrong = (doors: Doors, error: unknown): Refusal => {
  doors.report(error)
  return doors.mayTryAgain(error)
    ? refuse('again', 'We could not finish this just now. Send the same again, with the same changeId')
    : refuse(
        'server',
        'Something went wrong on our side, and we have noted it. Look at the file before you go on. Sending the same again with the same changeId never does it twice',
      )
}
export const routeOf =
  (doors: Doors) =>
  ({ method, path, answer }: Page): Route =>
    route(
      method,
      path,
      (ask) =>
        Effect.catchCause(
          Effect.suspend(() => answer(ask)),
          (cause) => Effect.sync(() => refused(wentWrong(doors, Cause.squash(cause)))),
        ),
      { maxBytes: Number.POSITIVE_INFINITY },
    )
