import { roles } from '@office/core'
import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

const Rest = z.object({ id: z.string(), draft: z.string().optional(), role: z.enum(roles) }).readonly()
export type Rest = z.infer<typeof Rest>
export const RestsOn = z.array(Rest).readonly()
export type RestsOn = z.infer<typeof RestsOn>
export const DidBefore = z.looseObject({ rests: RestsOn.optional() }).readonly()
export type DidBefore = z.infer<typeof DidBefore>

export const sent = defineTable('sent', {
  one: {
    gives: z.object({ print: z.string(), request_id: z.string().nullable(), did: DidBefore }),
    run: sql`select print, request_id, did from sent where app = ${given('app')} and change_id = ${given('changeId')}`,
  },
  shorten: {
    run: sql`update sent set did = did #- '{body,notes}' where at < now() - interval '90 days' and did #> '{body,notes}' is not null`,
  },
  drop: { run: sql`delete from sent where app = ${given('app')} and change_id = ${given('changeId')}` },
  add: {
    run: sql`insert into sent (app, change_id, request_id, print, did) values (${given('app')}, ${given('changeId')}, ${given('request')}, ${given('print')}, ${given('did')}::text::jsonb)`,
  },
})
