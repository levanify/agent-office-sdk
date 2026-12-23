import { z } from 'zod'
import { SheetId } from '../model/ids.ts'
import type { TraceStep } from '@office/draw'
const address = { sheet: SheetId, row: z.int(), column: z.int(), depth: z.int() } as const
const Pending = z.discriminatedUnion('kind', [
  z.object({ kind: z.literal('cell'), ...address }),
  z.object({ kind: z.literal('range'), ...address, toRow: z.int(), toColumn: z.int() }),
  z.object({ kind: z.literal('pivot'), ...address, offset: z.int().nonnegative() }),
  z.object({ kind: z.literal('end'), id: z.string() }),
])
export type Pending = z.infer<typeof Pending>
const Step = z
  .object({
    place: z.string(),
    pivotRow: z.string().optional(),
    from: z.string(),
    kind: z.enum(['linked', 'cited', 'no_source', 'calculated']).optional(),
    value: z.string().optional(),
    at: z.string().optional(),
    link: z.string().optional(),
    depth: z.int().optional(),
  })
  .transform(({ place, from, kind, depth, link, value, at, pivotRow }): TraceStep => ({
    place,
    from,
    ...(pivotRow === undefined ? {} : { pivotRow }),
    ...(kind === undefined ? {} : { kind }),
    ...(depth === undefined ? {} : { depth }),
    ...(link === undefined ? {} : { link }),
    ...(value === undefined ? {} : { value }),
    ...(at === undefined ? {} : { at }),
  }))
export const Cursor = z.object({
  pending: z.array(Pending),
  done: z.array(z.string()),
  way: z.array(z.string()),
  ready: z.array(Step),
  root: z.int(),
})
