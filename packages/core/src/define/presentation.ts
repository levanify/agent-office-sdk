import { z } from 'zod'
import { giving, taking, word } from './action.ts'
import { id, version } from './fields.ts'

const slide = z.string().min(1).max(200)
export const screen = taking({ slide, next: slide.optional(), previous: slide.optional(), black: z.boolean() })
export const presentationControl = z.union([taking({ action: z.enum(['next', 'previous', 'black', 'show', 'exit']) }), taking({ action: z.literal('jump'), slide })])
export const presentation = {
  session: id, sequence: version, expires: z.string(), status: word(['active', 'waiting', 'closed', 'rejected']),
  screen: giving({ slide, next: slide.optional(), previous: slide.optional(), black: z.boolean() }),
  pending: giving({ action: word(['next', 'previous', 'black', 'show', 'exit', 'jump']), slide: slide.optional() }).optional(),
} as const
export const presentationStates = { active: [], waiting: ['pending'], closed: [], rejected: [] } as const
export const showFields = ['session', 'sequence', 'expires', 'screen'] as const
