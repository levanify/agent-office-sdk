import { Place } from '@office/core'
import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'

export const Typing = z.object({ branch: z.string(), place: Place, connection: z.string(), person: z.string(), name: z.string(), colour: z.string() }).readonly()
export type Typing = z.infer<typeof Typing>
export const Artifact = z.object({
  id: z.string(), workspace_id: z.string(), type: z.string(), folder_id: z.string().nullable(), title: z.string(), revision: count, restricted: z.boolean(), moved_in: count, gone: z.boolean(), made_by: z.string().nullable(), first_from: z.string().nullable(),
  searched_to: count, server: z.string().nullable(), server_number: count, server_live: z.boolean(), typing: z.record(z.string(), Typing), settled_on: z.string().nullable(), signature: z.enum(['none', 'holds', 'ended']), uploaded: z.boolean(), role: count.nullable(),
}).readonly()
export type Artifact = z.infer<typeof Artifact>

export const artifact = defineTable('artifact', {
  hold: { run: sql`select from artifact where id = ${given('id')} and (${given('everything')} or role_on(${given('id')}) is not null) for no key update` },
  keepStill: { run: sql`select from artifact where id = ${given('id')} and (${given('everything')} or role_on(${given('id')}) is not null) for share` },
  one: { gives: Artifact, run: sql`select id, workspace_id, type, folder_id, title, revision, restricted, moved_in, gone, made_by, first_from, searched_to, server, server_number, coalesce(server_until > now(), false) as server_live, typing, settled_on::text as settled_on, signature, original is not null as uploaded, mine.role from (select role_on(${given('id')}) as role offset 0) mine cross join lateral (select a.*, mine.role as of_one from artifact a where a.id = ${given('id')} offset 0) its` },
  revisions: { gives: z.object({ id: z.string(), revision: count, gone: z.boolean() }), run: sql`select id, revision, gone from artifact where id = any (${given('ids')}) order by id for share` },
  saved: { run: sql`update artifact set revision = ${given('revision')}, changed_at = now(), server = ${given('server')}, server_number = ${given('number')}, server_until = now() + make_interval(secs => ${given('lease')}), settled_on = coalesce(${given('settled')}::date, settled_on) where id = ${given('id')} and revision = ${given('before')}` },
  savedBeside: { run: sql`update artifact set revision = ${given('revision')}, changed_at = now(), settled_on = coalesce(${given('settled')}::date, settled_on) where id = ${given('id')} and revision = ${given('before')} and server_number = ${given('number')}` },
  tellOwner: { gives: z.object({}), run: sql`select from pg_notify('office_files', ${given('file')})` },
  typing: { run: sql`update artifact set typing = typing || jsonb_build_object(${given('hold')}::text, ${given('typing')}::text::jsonb) where id = ${given('id')} and server = ${given('server')}` },
  renew: { run: sql`update artifact set server = ${given('server')}, server_until = now() + make_interval(secs => ${given('lease')}), server_number = case when server = ${given('server')} then server_number else server_number + 1 end, typing = case when server = ${given('server')} and server_until > now() then typing else '{}' end where id = ${given('id')} and (server is null or server = ${given('server')} or coalesce(server_until <= now(), true))` },
  settled: { run: sql`update artifact set settled_on = ${given('on')}::date where id = ${given('id')}` },
  signatureEnded: { run: sql`update artifact set signature = 'ended' where id = ${given('id')} and signature = 'holds'` },
  original: { gives: z.object({ original: z.string().nullable(), original_name: z.string().nullable() }), run: sql`select original, original_name from artifact where id = ${given('id')}` },
  came: { gives: z.object({ original_name: z.string().nullable(), made_at: z.date(), maker: z.string().nullable() }), run: sql`select original_name, made_at, (select name from person where person.id = made_by) as maker from artifact where id = ${given('id')}` },
  began: { run: sql`update artifact set settled_on = ${given('on')}::date, original = ${given('original')}, original_name = ${given('name')}, signature = ${given('signature')} where id = ${given('id')}` },
  searched: { run: sql`update artifact set searched_to = ${given('revision')} where id = ${given('id')} and searched_to <= ${given('revision')}` },
  notSearched: { run: sql`update artifact set searched_to = -1 where id = ${given('id')}` },
  anyRestricted: { gives: z.object({ any: z.boolean() }), run: sql`select exists (select from artifact where restricted and not gone) as any` },
  restrict: { run: sql`update artifact set restricted = ${given('on')} where id = ${given('id')}` },
  toWorkspace: { run: sql`update artifact set workspace_id = ${given('workspace')}, folder_id = null, moved_in = 0 where id = ${given('id')}` },
  madeIn: { gives: z.object({ id: z.string(), title: z.string(), revision: count, role: count.nullable() }), run: sql`select id, title, revision, role_on(id) as role from artifact where made_in = ${given('request')} and not gone` },
  longGone: { gives: z.object({ id: z.string(), original: z.string().nullable() }), run: sql`select id, original from artifact where gone and gone_at < now() - make_interval(days => ${given('days')}) order by id limit ${given('most')} for update skip locked` },
  forget: { run: sql`delete from artifact where id = ${given('id')} and gone` },
})
