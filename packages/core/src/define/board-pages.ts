import { z } from 'zod'
import { taking } from './action.ts'

const placement = taking({
  file: z
    .string()
    .startsWith('up_')
    .max(200)
    .optional()
    .describe('Another completed PDF or PPTX upload owned by you. The first placement always uses from.'),
  page: z.int().positive().describe('One-based PDF page or PowerPoint slide number'),
  mode: z.enum(['backdrop', 'editable']).describe('A locked picture, or editable text frames for supported pages'),
  x: z.number(),
  y: z.number(),
  scale: z.number().positive().max(16).describe('Board units per point'),
})
export const boardPages = taking({ pages: z.array(placement).min(1).max(32) })
export type BoardPlacement = Readonly<z.output<typeof placement>>
export const boardPageEdits = Object.freeze([
  'addFrame',
  'reparentFrame',
  'renameFrame',
  'lockFrame',
  'insertPicture',
] as const)
