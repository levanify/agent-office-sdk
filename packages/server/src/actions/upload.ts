import { DateTime, Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { limits } from '../access/limits.data.ts'
import { locate } from '../access/location.ts'
import { needs, notThere, roleFrom } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import { upload as uploads } from '../store/upload.ts'
import { workspace } from '../store/workspace.ts'
import { freshId, freshKey, printOf } from '../store/together/transaction.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'

interface Input {
  readonly name: string
  readonly size: number
  readonly in?: string | undefined
  readonly changeId: string
}
const mostBytes = limits.bytes.upload
const answer = (call: Call, id: string, key: string): Answer => ({
  body: {
    uploadId: id,
    url: `${call.desk.origin}/v1/uploads/${id}?key=${key}`,
    expires: DateTime.formatIso(DateTime.add(DateTime.nowUnsafe(), { minutes: 10 })),
    arrived: false,
  },
  did: { upload: id, rests: [] },
})
export const upload = (): Carried =>
  carry(actions.upload, {
    run: (work: Work, call: Call, input: Input): Effect.Effect<Answer | Refusal, Trouble> =>
      Effect.gen(function* () {
        if (input.size > mostBytes) return refuse('invalid', 'A file can be 100 MB at most')
        const at = input.in === undefined ? undefined : yield* locate(work.tx, call.who, input.in, undefined)
        if (isRefusal(at)) return at
        const no =
          at === undefined
            ? undefined
            : needs(roleFrom((yield* work.tx.one(workspace.one, { id: at.workspace }))?.role), 'editor')
        if (no !== undefined) return no
        const id = freshId('up'),
          key = freshKey('uk')
        yield* work.tx.tell(uploads.add, { id, name: input.name, size: input.size, print: printOf(key) })
        return answer(call, id, key)
      }),
    again: (work, call, _input, did) =>
      Effect.gen(function* () {
        const id = String(did['upload']),
          its = yield* work.tx.one(uploads.one, { id })
        if (its === undefined) return notThere()
        if (its.arrived) return { body: { uploadId: id, arrived: true } }
        const key = freshKey('uk')
        yield* work.tx.tell(uploads.renew, { id, print: printOf(key) })
        return answer(call, id, key)
      }),
  })
