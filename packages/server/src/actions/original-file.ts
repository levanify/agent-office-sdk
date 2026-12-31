import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, type Refusal } from '@office/core'
import type { About, Work } from '../artifacts/keeper.ts'
import { paperOf } from '../artifacts/paper.ts'
import type { PdfFiles, PdfInputs } from '../artifacts/pdf-files.ts'
import type { NotCurrent, PlacedLink } from '../artifacts/served-type.ts'
import { notChecked } from './download-notes.ts'

export interface Made {
  readonly notes?: readonly string[]
  readonly sources?: PdfInputs['sources']
  readonly output?: PdfFiles['output']
  readonly bytes: Uint8Array
  readonly type: string
  readonly name: string
  readonly notCurrent: readonly NotCurrent[]
  readonly links: readonly PlacedLink[]
  readonly revision: number
  readonly notExact?: readonly string[]
}
interface Arrived {
  readonly path: string
  readonly name: string | null
  readonly title: string
  readonly isAsSigned: boolean
  readonly revision: number
}
const goesOutUnchecked: ReadonlySet<Refusal['refused']> = new Set(['too_large', 'took_too_long', 'again'])
const endingOf = (name: string | null): string | undefined => /\.([a-z]+)$/i.exec(name ?? '')?.[1]?.toLowerCase()

export const asItArrived = Effect.fn('asItArrived')(function* (
  work: Work,
  about: About,
  { path, name, title, isAsSigned, revision }: Arrived,
): Effect.fn.Return<Made | Refusal, Trouble> {
  const { row, type } = about
  const arrived = yield* work.apart('write', 'original', () =>
    Effect.gen(function* () {
      return {
        takes: {
          of: { ...(yield* paperOf(work, about, 0)), title },
          how: { copy: 'full', format: 'office', place: undefined },
        },
        revision: 0,
      }
    }),
  )
  if (isRefusal(arrived) && !goesOutUnchecked.has(arrived.refused)) return arrived
  const checked = isRefusal(arrived) ? undefined : arrived.made
  const bytes = yield* work.world.files.get(work.asking.organisation, path),
    signatures =
      row.signature === 'none'
        ? undefined
        : yield* work.apart('signatures', row.id, () => Effect.succeed({ takes: { bytes }, revision: 0 }))
  if (isRefusal(signatures) && !goesOutUnchecked.has(signatures.refused)) return signatures
  const isUnchecked = checked === undefined || isRefusal(signatures)
  return {
    bytes,
    notes: [...(isUnchecked ? [notChecked] : []), ...(isRefusal(signatures) ? [] : (signatures?.made ?? []))],
    type: 'application/octet-stream',
    name: isAsSigned
      ? `${title}.${checked?.ending ?? endingOf(name) ?? type.endings[0] ?? 'bin'}`
      : (name ?? `${row.title}.${type.endings[0] ?? 'bin'}`),
    notCurrent: (checked?.notCurrent ?? []).map(({ place: at, state, lastKnown }) => ({
      place: at,
      state,
      ...(lastKnown === undefined ? {} : { lastKnown }),
    })),
    links: [],
    revision,
  }
})
