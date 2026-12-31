import { Effect, Schema } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { faultsInWords, gainedFaults, type Fault } from '@office/ooxml'
import type { About, Work } from './keeper.ts'
import { paperOf } from './paper.ts'
import type { Copy } from './served-type.ts'

interface Leaving {
  readonly copy: Copy
  readonly revision: number
  readonly faults: readonly Fault[]
}
class DamagedFile extends Schema.TaggedError<DamagedFile, { readonly brand: unique symbol }>()('DamagedFile', {
  message: Schema.String,
  cause: Schema.optional(Schema.Defect()),
}) {}
export const whyNotGiven = Effect.fn('whyNotGiven')(function* (
  work: Work,
  about: About,
  { copy, revision, faults }: Leaving,
): Effect.fn.Return<Refusal | undefined, Trouble> {
  if (faults.length === 0) return undefined
  const { row } = about,
    first = yield* work.apart('write', `first ${copy}`, () =>
      Effect.gen(function* () {
        return {
          takes: {
            of: yield* paperOf(work, { ...about, draft: undefined }, 0),
            how: { copy, format: 'office', place: undefined },
          },
          revision: 0,
        }
      }),
    )
  if (isRefusal(first)) return first
  const { fresh, spread } = gainedFaults(faults, first.made.faults),
    at = `${row.id}, version ${revision}, copy "${copy}"`
  if (spread.length > 0)
    work.world.report(
      new DamagedFile({
        message: `A fault that a customer's file came with is in more places now. The file was given out. ${at}: ${faultsInWords(spread)}`,
      }),
    )
  if (fresh.length === 0) return undefined
  work.world.report(
    new DamagedFile({
      message: `We wrote a file with faults that it did not have at first, so nobody got it. ${at}: ${faultsInWords(fresh)}`,
    }),
  )
  return refuse(
    'unsupported',
    'We could not write this file without a fault that Office might have to repair, so we did not give it out. Nothing is lost here. We have been told. Until it is fixed, take an earlier version with "revision", or a PDF',
  )
})
