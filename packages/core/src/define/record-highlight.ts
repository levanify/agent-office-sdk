import { z } from 'zod'
import { giving } from './action.ts'

export const recordColor = z.string().regex(/^#[0-9a-fA-F]{6}$/)
export const recordHighlight = giving({ color: recordColor, priority: z.int().positive().max(64) })
export type RecordHighlight = Readonly<z.infer<typeof recordHighlight>>
