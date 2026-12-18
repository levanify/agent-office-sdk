import { z } from 'zod'
import { defineTogether, given, sql } from '../db/table.ts'

export const forgetting = defineTogether(['snapshot', 'export', 'artifact', 'folder', 'workspace'], {
  paths: { gives: z.object({ path: z.string() }), run: sql`select path from snapshot where artifact_id = ${given('artifact')} union all select path from export where artifact_id = ${given('artifact')}` },
})
