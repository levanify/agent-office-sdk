import { giving, turnedInto, readAs, actions, type ActionName } from '@office/core'
import { Result, Schema } from 'effect'
import { freshId, printOfContent } from '../store/together/transaction.ts'

const Handed = giving({
  changeId: Schema.optional(Schema.Unknown),
  request: Schema.optional(Schema.Unknown),
  seen: Schema.optional(Schema.Array(Schema.Unknown)),
})
const Seen = turnedInto(Schema.String, (seen) => seen.split('.')[0])
const Generation = turnedInto(Schema.String.check(Schema.isPattern(/^g\d+-/)), (id) => id.split('-')[0])
function forThisFile(name: ActionName, { changeId, request: _request, seen: _seen, ...wish }: typeof Handed.Type) {
  const begun = name === 'create' ? Result.getOrUndefined(readAs(Generation, changeId)) : undefined
  return begun === undefined ? {} : { changeId: `${begun}-${printOfContent({ name, changeId, wish })}` }
}
export const paperwork: ReadonlySet<string> = new Set(['changeId', 'request'])
export interface Called {
  readonly input: unknown
  readonly isOurId: boolean
}
export function withPaperwork(name: ActionName, asked: unknown, generation: string): Called {
  const handed = Result.getOrUndefined(readAs(Handed, asked))
  if (handed === undefined) return { input: asked, isOurId: false }
  const request = Result.getOrUndefined(readAs(Seen, handed.seen?.[0])),
    isOurId = actions[name].kind !== 'reads' && handed.changeId === undefined
  return {
    isOurId,
    input: {
      ...(request === undefined ? {} : { request }),
      ...(isOurId
        ? { changeId: `${generation}-${request === undefined ? freshId('x') : printOfContent({ name, handed })}` }
        : {}),
      ...handed,
      ...forThisFile(name, handed),
    },
  }
}
