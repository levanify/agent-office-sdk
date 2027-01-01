import { giving, refuse, roles, type Refusal } from '@office/core'
import { Schema } from 'effect'
import { defineTable, given, sql } from './db/table.ts'

const Rest = Schema.Struct({ id: Schema.String, draft: Schema.optional(Schema.String), role: Schema.Literals(roles) })
export type Rest = typeof Rest.Type
export const RestsOn = Schema.Array(Rest)
export type RestsOn = typeof RestsOn.Type
export const DidBefore = giving({ rests: Schema.optional(RestsOn), workspace: Schema.optional(Schema.String) })
export type DidBefore = typeof DidBefore.Type

export const sent = defineTable('sent', {
  one: {
    gives: Schema.Struct({ print: Schema.String, request_id: Schema.NullOr(Schema.String), did: DidBefore }),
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

export function mayUseChangeId(id: string, generation: string): Refusal | undefined {
  if (id.startsWith(`${generation}-`)) return undefined
  return /^g\d+-/.test(id)
    ? refuse('went_back', 'We went back to an earlier state since this was begun. Please look again, and begin anew')
    : refuse('invalid', `Begin your changeId with "${generation}-"`)
}
export const usedForSomethingElse = (): Refusal =>
  refuse('invalid', 'This changeId was used for something else already')
