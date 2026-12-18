import { z } from 'zod'
import { Change, StoredEdit } from '../changes/change.ts'
import { roles } from '../define/role.ts'
import { listOf, record } from '../define/ids.ts'

const turn = z.int().nonnegative()
const person = record({ id: z.string(), name: z.string(), colour: z.string(), connection: z.string(), place: z.string().optional() })
export type PersonHere = z.infer<typeof person>

export const FromBrowser = z.discriminatedUnion('kind', [
  record({ kind: z.literal('hello'), artifact: z.string(), draft: z.string().optional(), revision: z.int().optional(), ticket: z.string() }),
  record({ kind: z.literal('change'), turn, base: z.int(), changeId: z.string(), edits: listOf(StoredEdit), says: z.string().optional() }),
  record({ kind: z.literal('hold'), turn, place: z.string() }),
  record({ kind: z.literal('release'), turn }),
  record({ kind: z.literal('here'), place: z.string() }),
])
export type FromBrowser = z.infer<typeof FromBrowser>

export const FromServer = z.discriminatedUnion('kind', [
  record({ kind: z.literal('welcome'), connection: z.string(), revision: z.int(), role: z.enum(roles), title: z.string(), generation: z.string(), people: listOf(person), missed: listOf(Change).optional(), reload: z.boolean() }),
  record({ kind: z.literal('changed'), change: Change, yours: turn.optional() }),
  record({ kind: z.literal('refused'), turn, reason: z.string(), message: z.string(), by: z.string().optional(), place: z.string().optional() }),
  record({ kind: z.literal('held'), turn }),
  record({ kind: z.literal('holding'), place: z.string(), by: person.optional() }),
  record({ kind: z.literal('people'), people: listOf(person) }),
  record({ kind: z.literal('closed'), why: z.enum(['no_access', 'deleted', 'restored', 'maintenance', 'moved']) }),
])
export type FromServer = z.infer<typeof FromServer>
