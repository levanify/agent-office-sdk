import { z } from 'zod'
import { taking, giving } from './action.ts'
import { id, version } from './fields.ts'

const point = taking({ x: z.number(), y: z.number() })
const location = taking({ page: z.int().positive(), zoom: z.number().positive().max(16) })
const view = z.union([location, location.extend({ position: point, anchor: point })])
const action = z.literal('pdf.navigate')
const update = { action, session: id, sequence: z.int().positive() }
export const pdfCommand = z.discriminatedUnion('step', [
  taking({ action, step: z.literal('start'), revision: version, view }),
  taking({ action, step: z.enum(['inspect', 'poll', 'resume']), session: id }),
  taking({ ...update, step: z.literal('set'), view }),
  taking({ ...update, step: z.enum(['back', 'forward', 'close']) }),
])
export const pdfScreen = giving({
  page: z.int().positive(),
  zoom: z.number().positive(),
  canBack: z.boolean(),
  canForward: z.boolean(),
  frame: giving({ x: z.number(), y: z.number(), width: z.number().positive(), height: z.number().positive() }),
  matrix: z.array(z.number()).length(6),
  inverse: z.array(z.number()).length(6),
})
