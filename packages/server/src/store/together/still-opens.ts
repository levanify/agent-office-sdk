import { z } from 'zod'
import { defineTogether, given, sql } from '../db/table.ts'

export const stillOpens = defineTogether(['artifact', 'workspace', 'draft', 'draft_file', 'grant'], {
  all: { gives: z.object({ open: z.boolean() }), run: sql`select coalesce(bool_and(still_opens(x.id, nullif(x.draft, ''), x.role)), true) as open from unnest(${given('ids')}::text[], ${given('drafts')}::text[], ${given('roles')}::integer[]) x(id, draft, role)` },
})
