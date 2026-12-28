import { actions, type ActionName } from '@office/core'
import { z } from 'zod'
import { freshId, printOfContent } from '../store/together/transaction.ts'

const Handed = z.looseObject({
  changeId: z.unknown().optional(),
  request: z.unknown().optional(),
  seen: z.array(z.unknown()).optional(),
})
const Seen = z.string().transform((seen) => seen.split('.')[0])
const Generation = z
  .string()
  .regex(/^g\d+-/)
  .transform((id) => id.split('-')[0])
function forThisFile(name: ActionName, { changeId, request: _request, seen: _seen, ...wish }: z.infer<typeof Handed>) {
  const begun = name === 'create' ? Generation.safeParse(changeId).data : undefined
  return begun === undefined ? {} : { changeId: `${begun}-${printOfContent({ name, changeId, wish })}` }
}
export const paperwork: ReadonlySet<string> = new Set(['changeId', 'request'])
export interface Called {
  readonly input: unknown
  readonly isOurId: boolean
}
export function withPaperwork(name: ActionName, asked: unknown, generation: string): Called {
  const handed = Handed.safeParse(asked).data
  if (handed === undefined) return { input: asked, isOurId: false }
  const request = Seen.safeParse(handed.seen?.[0]).data,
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
