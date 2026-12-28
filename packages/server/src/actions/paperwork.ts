import { actions, type ActionName } from '@office/core'
import { z } from 'zod'
import { freshId, printOfContent } from '../store/together/transaction.ts'

const Handed = z.looseObject({
  changeId: z.unknown().optional(),
  request: z.unknown().optional(),
  seen: z.array(z.string()).optional(),
})
export const paperwork: ReadonlySet<string> = new Set(['changeId', 'request'])
export interface Called {
  readonly input: unknown
  readonly isOurId: boolean
}
export function withPaperwork(name: ActionName, asked: unknown, generation: string): Called {
  const handed = Handed.safeParse(asked).data
  if (handed === undefined) return { input: asked, isOurId: false }
  const [first] = handed.seen ?? [],
    isOurId = actions[name].kind !== 'reads' && handed.changeId === undefined
  return {
    isOurId,
    input: {
      ...(first === undefined ? {} : { request: first.split('.')[0] }),
      ...(isOurId
        ? { changeId: `${generation}-${first === undefined ? freshId('x') : printOfContent({ name, handed })}` }
        : {}),
      ...handed,
    },
  }
}
