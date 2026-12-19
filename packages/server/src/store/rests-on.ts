import { roles } from '@office/core'
import { z } from 'zod'

const Rest = z.object({ id: z.string(), draft: z.string().optional(), role: z.enum(roles) }).readonly()
export type Rest = z.infer<typeof Rest>
export const RestsOn = z.array(Rest).readonly()
export type RestsOn = z.infer<typeof RestsOn>
export const DidBefore = z.looseObject({ rests: RestsOn.optional() }).readonly()
export type DidBefore = z.infer<typeof DidBefore>
