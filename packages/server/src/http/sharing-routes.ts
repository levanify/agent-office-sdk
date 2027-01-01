import { randomUUID } from 'node:crypto'
import { type Page, type Ask, idIn } from './route.ts'
import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import {
  answerSharing,
  ROLES,
  AccessRefused,
  AccessUnreachable,
  type AccessFailure,
  type SharedItem,
} from '@agent-access/client/effect'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { unlessShut } from '../access/why-shut.ts'
import { addressOfFile } from '../actions/address.ts'
import { perform } from '../actions/perform.ts'
import { refused, statusOf } from './answers.ts'
import { keyOf } from './caller.ts'
import type { Doors } from './doors.ts'

type Change =
  | { readonly kind: 'give'; readonly to: string; readonly role: string }
  | { readonly kind: 'remove'; readonly from: string }
const failed = ({ refused: why, message }: Refusal): AccessFailure => {
  const status = statusOf(why)
  return status === 503
    ? new AccessUnreachable({ message })
    : new AccessRefused({
        code: status === 404 ? 'not_found' : status === 403 ? 'forbidden' : 'invalid',
        message,
      })
}

export function sharingRoutes(doors: Doors): readonly Page[] {
  const { people, visitors, settings, desk, origin } = doors
  const answer = (ask: Ask): Effect.Effect<Response, AccessFailure | Trouble> =>
    Effect.gen(function* () {
      const id = idIn(ask),
        key = keyOf(ask, doors),
        by = isRefusal(key) ? key : yield* unlessShut(() => visitors.person(key))
      if (isRefusal(key) || isRefusal(by)) return refused(isRefusal(key) ? key : refuse('no_session', 'Sign in first'))
      const its = yield* settings.shared(key, id)
      if (isRefusal(its)) return refused(its)
      const change = (asked: Change): Effect.Effect<void, AccessFailure | Trouble> =>
        Effect.gen(function* () {
          const done = yield* perform(desk, { key }, 'share', {
            id,
            change: asked,
            changeId: `${its.generation}-${randomUUID()}`,
          })
          if (isRefusal(done)) return yield* failed(done)
          if (done['status'] !== 'waiting_for_approval') return
          const waits = String(done['approvalUrl']).split('/').at(-1) ?? '',
            agreed = yield* perform(desk, { key }, 'decide', {
              id: waits,
              decisions: [{ item: waits, choice: 'approve' }],
              changeId: `${its.generation}-${randomUUID()}`,
            })
          if (isRefusal(agreed)) return yield* failed(agreed)
        })
      const item: SharedItem<AccessFailure | Trouble> = {
        name: its.name,
        url: id.startsWith('w_') ? `${origin}/folders/${id}` : addressOfFile(origin, id),
        organization: its.organisation,
        roles: its.role === 'owner' ? ROLES : [],
        publicly: false,
        ...(its.showsOthers
          ? {
              warning:
                'It shows content from other files. Whoever opens it sees that content too, also when they cannot open those files.',
            }
          : {}),
        list: Effect.gen(function* () {
          const now = yield* settings.shared(key, id)
          if (isRefusal(now)) return yield* failed(now)
          return now.shares
        }),
        put: ({ principal, role }) => change({ kind: 'give', to: principal, role }),
        remove: (principal) => change({ kind: 'remove', from: principal }),
      }
      return yield* answerSharing(people, ask.request, by, item)
    })
  return [{ method: ['GET', 'POST', 'DELETE'], path: '/v1/sharing/:id', answer }]
}
