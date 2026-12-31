import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { AccessError, answerSharing, ROLES, type SharedItem } from '@agent-access/client'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { Hono, type Context } from 'hono'
import { unlessShut } from '../access/why-shut.ts'
import { addressOfFile } from '../actions/address.ts'
import { perform } from '../actions/perform.ts'
import { refused, statusOf } from './answers.ts'
import { keyOf } from './caller.ts'
import type { Doors } from './doors.ts'

type Change =
  | { readonly kind: 'give'; readonly to: string; readonly role: string }
  | { readonly kind: 'remove'; readonly from: string }
const failed = ({ refused: why, message }: Refusal): AccessError =>
  new AccessError(
    statusOf(why) === 404
      ? 'not_found'
      : statusOf(why) === 503
        ? 'upstream'
        : statusOf(why) === 403
          ? 'forbidden'
          : 'invalid',
    message,
  )

export function sharingRoutes(doors: Doors): Hono {
  const app = new Hono(),
    { people, visitors, settings, desk, origin } = doors
  const answer = (c: Context): Effect.Effect<Response, Trouble> =>
    Effect.gen(function* () {
      const id = c.req.param('id') ?? '',
        key = keyOf(c, doors),
        by = isRefusal(key) ? key : yield* unlessShut(() => visitors.person(key))
      if (isRefusal(key) || isRefusal(by))
        return refused(c, isRefusal(key) ? key : refuse('no_session', 'Sign in first'))
      const its = yield* settings.shared(key, id)
      if (isRefusal(its)) return refused(c, its)
      const change = (asked: Change): Effect.Effect<void, Trouble> =>
        Effect.gen(function* () {
          const done = yield* perform(desk, { key }, 'share', {
            id,
            change: asked,
            changeId: `${its.generation}-${crypto.randomUUID()}`,
          })
          if (isRefusal(done)) throw failed(done)
          if (done['status'] !== 'waiting_for_approval') return
          const waits = String(done['approvalUrl']).split('/').at(-1) ?? '',
            agreed = yield* perform(desk, { key }, 'decide', {
              id: waits,
              decisions: [{ item: waits, choice: 'approve' }],
              changeId: `${its.generation}-${crypto.randomUUID()}`,
            })
          if (isRefusal(agreed)) throw failed(agreed)
        })
      const item: SharedItem = {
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
        list: () =>
          Effect.gen(function* () {
            const now = yield* settings.shared(key, id)
            if (isRefusal(now)) throw failed(now)
            return now.shares
          }),
        put: ({ principal, role }) => change({ kind: 'give', to: principal, role }),
        remove: (principal) => change({ kind: 'remove', from: principal }),
      }
      return yield* Effect.promise(() => answerSharing(people, c.req.raw, by, item))
    })
  app.on(['GET', 'POST', 'DELETE'], '/v1/sharing/:id', answer)
  return app
}
