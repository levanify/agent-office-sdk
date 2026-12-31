import { Schema } from 'effect'
import { defineTogether, given, sql } from '../db/table.ts'

export const forgetting = defineTogether(
  [
    'snapshot',
    'export',
    'upload',
    'given_copy',
    'source_file',
    'artifact',
    'request',
    'look',
    'change',
    'draft',
    'approval',
    'folder_change',
    'workspace',
    'folder',
  ],
  {
    holdOverdue: {
      run: sql`select from workspace w where exists (select from artifact a where a.workspace_id = w.id and a.gone and a.gone_at < now() - make_interval(days => ${given('days')})) or exists (select from folder f where f.workspace_id = w.id and f.gone and f.gone_at < now() - make_interval(days => ${given('days')})) order by w.id for no key update`,
    },
    paths: {
      gives: Schema.Struct({ path: Schema.String }),
      run: sql`select path from snapshot where artifact_id = ${given('artifact')} union all select path from export where artifact_id = ${given('artifact')} union all select path from given_copy where artifact_id = ${given('artifact')}`,
    },
    needed: {
      gives: Schema.Struct({ path: Schema.String }),
      run: sql`select p.path from unnest(${given('paths')}::text[]) p (path) where exists (select from snapshot x where x.path = p.path) or exists (select from export x where x.path = p.path) or exists (select from upload x where x.path = p.path) or exists (select from source_file x where x.path = p.path) or exists (select from given_copy x where x.path = p.path) or exists (select from artifact x where x.original = p.path)`,
    },
    requests: {
      run: sql`delete from request r where r.started_at < now() - interval '30 days' and not exists (select from look x where x.request_id = r.id) and not exists (select from change x where x.request_id = r.id) and not exists (select from draft x where x.request_id = r.id)
    and not exists (select from approval x where x.request_id = r.id) and not exists (select from folder_change x where x.request_id = r.id) and not exists (select from artifact x where x.made_in = r.id)`,
    },
  },
)
