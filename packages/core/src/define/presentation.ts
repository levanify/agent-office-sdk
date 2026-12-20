import { z } from 'zod'
import { giving, taking, word } from './action.ts'
import { id, version } from './fields.ts'

const slide = z.string().min(1).max(200)
export const screen = taking({ slide, next: slide.optional(), previous: slide.optional(), black: z.boolean(), playback: z.enum(['playing', 'looping', 'paused', 'stopped']).optional() })
const coordinate = z.number().min(0).max(1)
export const audienceMark = z.discriminatedUnion('action', [
  taking({ action: z.literal('erase') }),
  taking({ action: z.literal('laser'), x: coordinate, y: coordinate, ttl: z.int().min(100).max(10_000).optional() }),
  taking({ action: z.literal('ink'), points: z.array(taking({ x: coordinate, y: coordinate })).min(2).max(256).readonly() }),
])
export type AudienceMark = z.output<typeof audienceMark>
export const presentationControl = z.union([audienceMark, taking({ action: z.enum(['play', 'pause', 'loop', 'next', 'previous', 'black', 'show', 'exit']) }), taking({ action: z.literal('jump'), slide })])
export const presentation = {
  session: id, sequence: version, expires: z.string(), status: word(['active', 'waiting', 'closed', 'rejected']),
  screen: giving({ slide, next: slide.optional(), previous: slide.optional(), black: z.boolean(), playback: word(['playing', 'looping', 'paused', 'stopped']).optional() }),
  pending: giving({ action: word(['play', 'pause', 'loop', 'next', 'previous', 'black', 'show', 'exit', 'jump', 'laser', 'ink', 'erase']), slide: slide.optional(),
    x: z.number().optional(), y: z.number().optional(), ttl: z.int().optional(), points: z.array(giving({ x: z.number(), y: z.number() })).optional() }).optional(),
} as const
export const presentationStates = { active: [], waiting: ['pending'], closed: [], rejected: [] } as const
export const showFields = ['session', 'sequence', 'expires', 'screen'] as const
