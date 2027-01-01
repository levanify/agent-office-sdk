import { Schema } from 'effect'
import { date } from '@office/core'
import { count, defineTable, given, sql } from './db/table.ts'
import { Decided } from './review-item.ts'

export const ChangeRow = Schema.Struct({
  id: Schema.String,
  revision: count,
  change_id: Schema.String,
  person_id: Schema.String,
  via: Schema.Literals(['web', 'host_view', 'agent', 'merge', 'system']),
  connection: Schema.String,
  request_id: Schema.String,
  undoes: Schema.Array(Schema.String),
  says: Schema.String,
  at: date,
  moved: count,
  recorded: Schema.instanceOf(Uint8Array),
  relied: Schema.Unknown,
})
export type ChangeRow = typeof ChangeRow.Type

export const change = defineTable('change', {
  add: {
    run: sql`insert into change (artifact_id, branch, revision, id, change_id, person_id, via, session_id, connection, request_id, undoes, says, at, moved, recorded, relied, decided, edited, went)
    values (${given('artifact')}, ${given('branch')}, ${given('revision')}, ${given('id')}, ${given('changeId')}, coalesce(${given('person')}, me()), ${given('via')}, my_session(), ${given('connection')}, ${given('request')}, ${given('undoes')}, ${given('says')}, ${given('at')}, ${given('moved')}, ${given('recorded')}, ${given('relied')}::text::jsonb, ${given('decided')}::text::jsonb, ${given('edited')}, ${given('went')})`,
  },
  between: {
    gives: ChangeRow,
    run: sql`select id, revision, change_id, person_id, via, connection, request_id, undoes, says, at, moved, recorded, relied from change where artifact_id = ${given('artifact')} and branch = ${given('branch')} and revision > ${given('after')} and revision <= ${given('to')} order by revision`,
  },
  recorded: {
    gives: Schema.Struct({ recorded: Schema.instanceOf(Uint8Array) }),
    run: sql`select recorded from change where artifact_id = ${given('artifact')} and branch = ${given('branch')} and revision > ${given('after')} and revision <= ${given('to')} order by revision`,
  },
  went: {
    gives: Schema.Struct({
      id: Schema.String,
      revision: count,
      undoes: Schema.Array(Schema.String),
      went: Schema.instanceOf(Uint8Array),
    }),
    run: sql`select id, revision, undoes, went from change where artifact_id = ${given('artifact')} and branch = ${given('branch')} and revision > ${given('after')} and revision <= ${given('to')} and went is not null order by revision`,
  },
  list: {
    gives: Schema.Struct({
      id: Schema.String,
      revision: count,
      person_id: Schema.String,
      at: date,
      says: Schema.String,
      via: Schema.String,
      request_id: Schema.String,
      decided: Schema.NullOr(Schema.Array(Decided)),
      edited: Schema.Boolean,
    }),
    run: sql`select id, revision, person_id, at, says, via, request_id, decided, edited from change where artifact_id = ${given('artifact')} and branch = ${given('branch')} and revision < ${given('before')} and revision > ${given('since')} order by revision desc limit ${given('limit')}`,
  },
  reliedIn: {
    gives: Schema.Struct({ id: Schema.String, relied: Schema.Unknown }),
    run: sql`select id, relied from change where artifact_id = ${given('artifact')} and branch = ${given('branch')} and relied is not null order by revision`,
  },
  find: {
    gives: Schema.Struct({
      id: Schema.String,
      artifact_id: Schema.String,
      branch: Schema.String,
      revision: count,
      request_id: Schema.String,
      undoes: Schema.Array(Schema.String),
    }),
    run: sql`select id, artifact_id, branch, revision, request_id, undoes from change where id = any (${given('ids')})`,
  },
  ofRequest: {
    gives: Schema.Struct({ id: Schema.String, artifact_id: Schema.String, revision: count }),
    run: sql`select id, artifact_id, revision from change where request_id = ${given('request')} and branch = 'main' and via <> 'system' order by artifact_id, revision`,
  },
  undoing: {
    gives: Schema.Struct({ id: Schema.String, revision: count, undoes: Schema.Array(Schema.String) }),
    run: sql`select id, revision, undoes from change where undoes && ${given('ids')} and branch = 'main'`,
  },
  forget: { run: sql`delete from change where artifact_id = ${given('artifact')}` },
})
