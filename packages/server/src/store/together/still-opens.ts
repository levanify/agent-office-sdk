import { Schema } from 'effect'
import { defineTogether, given, sql } from '../db/table.ts'

export const stillOpens = defineTogether(['artifact', 'workspace', 'draft', 'draft_file', 'grant'], {
  all: {
    gives: Schema.Struct({ open: Schema.Boolean }),
    run: sql`select coalesce(bool_and(still_opens(x.id, nullif(x.draft, ''), x.role)), true) as open from unnest(${given('ids')}::text[], ${given('drafts')}::text[], ${given('roles')}::integer[]) x(id, draft, role)`,
  },
})
