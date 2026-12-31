import { z } from 'zod'
import { unpackedDrawing } from '../host/unpack.ts'
import type { Look, Old } from '../states/viewing.ts'

const text = z.string().optional(),
  yes = z.boolean().optional(),
  size = z.number().nonnegative(),
  line = z.looseObject({ name: z.string(), at: z.number(), size })
const Seen = z.looseObject({
  place: z.string(),
  name: z.string(),
  width: z.number().positive(),
  height: z.number().positive(),
  drawing: z.string(),
  notExact: z.array(z.string()).default([]),
  about: text,
  turns: z.looseObject({ number: z.number(), of: z.number(), before: text, after: text }),
  further: z.looseObject({ above: text, below: text, left: text, right: text }).default({}),
  grid: z
    .looseObject({
      sheet: z.string(),
      rows: z.array(line),
      columns: z.array(line),
      date1904: z.boolean(),
      cells: z.array(
        z.looseObject({
          at: z.string(),
          shown: z.string(),
          value: z.union([z.string(), z.number(), z.boolean(), z.null()]).optional(),
          formula: text,
          format: text,
          quoted: yes,
          across: z.number().optional(),
          down: z.number().optional(),
          why: text,
        }),
      ),
    })
    .optional(),
  spots: z
    .array(
      z.looseObject({
        id: z.string(),
        place: z.string(),
        kind: z.string(),
        frame: z.looseObject({ x: z.number(), y: z.number(), width: size, height: size }),
        text: z.string(),
        wording: z.looseObject({ size, bold: z.boolean(), align: z.string(), anchor: text }),
        linked: yes,
        why: text,
      }),
    )
    .default([]),
})
const Stale = z.looseObject({ place: z.string(), state: text })
export const Basis = z.looseObject({ request: z.string(), seen: z.string(), generation: z.string() })
export type Basis = z.infer<typeof Basis>
export const LookReply = Basis.extend({
  id: z.string(),
  type: z.string(),
  title: z.string().default(''),
  revision: z.number(),
  mayEdit: z.boolean().default(false),
  view: Seen.optional(),
  notCurrent: z.array(Stale).default([]),
})
export const EditReply = Basis.extend({ status: z.string(), change: text, approvalUrl: text, reviewUrl: text })
export const OpenReply = z.looseObject({ url: z.string(), place: text, draft: text })
export const Refused = z.looseObject({ error: z.looseObject({ refused: z.string(), message: z.string() }) })

export const oldIn = ({ notCurrent }: z.infer<typeof LookReply>): readonly Old[] =>
  notCurrent.map(({ place, state }) => ({ place, state }))
export const isAsOld = (one: readonly Old[], other: readonly Old[]): boolean =>
  one.length === other.length &&
  one.every(({ place, state }, i) => place === other[i]?.place && state === other[i].state)
export async function lookFrom(reply: z.infer<typeof LookReply>): Promise<Look | undefined> {
  const { view, title, type, revision, seen, mayEdit } = reply
  if (view === undefined) return undefined
  const { drawing, ...part } = view
  return {
    title,
    type,
    revision,
    seen,
    mayEdit,
    part: { ...part, picture: await unpackedDrawing(drawing) },
    old: oldIn(reply),
  }
}
