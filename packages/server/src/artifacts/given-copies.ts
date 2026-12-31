import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { contentsOf, copyRecordIn, withCopyRecord } from '@office/ooxml'
import { givenCopy, type GivenCopy } from '../store/given-copy.ts'
import { freshId, printOf } from '../store/together/transaction.ts'
import type { Work } from './keeper.ts'
import type { Copy } from './served-type.ts'

interface Giving {
  readonly artifact: string
  readonly revision: number
  readonly copy: Copy
}
export const markedCopy = Effect.fn('markedCopy')(function* (
  work: Work,
  its: Giving,
  written: Uint8Array,
): Effect.fn.Return<Uint8Array, Trouble> {
  const { files } = work.world,
    { organisation } = work.asking,
    contents = contentsOf(written),
    of = { ...its, contents: printOf(contents ?? freshId('g')) },
    there = yield* work.tx.one(givenCopy.same, of)
  if (there !== undefined) return yield* files.get(organisation, there.path)
  const id = freshId('g'),
    bytes = withCopyRecord(written, id),
    path = yield* files.put(organisation, 'given', bytes)
  if ((yield* work.tx.tell(givenCopy.add, { ...of, id, path })) === 1) return bytes
  const first = yield* work.tx.one(givenCopy.same, of)
  return first === undefined ? bytes : yield* files.get(organisation, first.path)
})
export const copyThatCame = Effect.fn('copyThatCame')(function* (
  work: Work,
  came: Uint8Array,
): Effect.fn.Return<GivenCopy | 'unknown' | undefined, Trouble> {
  const id = copyRecordIn(came)
  return id === undefined ? undefined : ((yield* work.tx.one(givenCopy.one, { id })) ?? 'unknown')
})
