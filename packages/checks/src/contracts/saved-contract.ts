import { roles } from '@office/core'
import { z } from 'zod'

const Role = z.enum(roles), Words = z.array(z.string()).readonly(), Anything = z.unknown()
const Action = z.strictObject({ kind: z.string(), role: Role, does: z.string(), roles: z.record(z.string(), Role).readonly().optional(), order: z.string().optional(), input: Anything, reply: Anything, errors: Words }).readonly()
const Edit = z.strictObject({ name: z.string(), does: z.string(), role: Role, refuses: Words, input: Anything, example: Anything }).readonly()
const Step = z.strictObject({ version: z.int(), stored: Anything, older: z.record(z.string(), Anything).readonly().optional() }).readonly()
export const Saved = z.strictObject({
  version: z.string(), speaks: Words, refusals: Words, addresses: Words,
  actions: z.record(z.string(), Action).readonly(), edits: z.record(z.string(), z.array(Edit).readonly()).readonly(),
  browser: z.strictObject({ sends: Anything, hears: Anything }).readonly(),
  recorded: z.record(z.string(), z.record(z.string(), Step).readonly()).readonly(),
  components: z.record(z.string(), z.string()).readonly(),
}).readonly()
export type SavedContract = z.infer<typeof Saved>
export type SavedAction = z.infer<typeof Action>
export type SavedEdit = z.infer<typeof Edit>
export type SavedStep = z.infer<typeof Step>
