import { date, Place } from '@office/core'
import { Schema } from 'effect'
import { count, countOrNull, defineTable, given, sql } from './db/table.ts'

export const Typing = Schema.Struct({
  branch: Schema.String,
  place: Place,
  connection: Schema.String,
  person: Schema.String,
  name: Schema.String,
  colour: Schema.String,
})
export type Typing = typeof Typing.Type
export const Artifact = Schema.Struct({
  id: Schema.String,
  workspace_id: Schema.String,
  type: Schema.String,
  folder_id: Schema.NullOr(Schema.String),
  title: Schema.String,
  revision: count,
  restricted: Schema.Boolean,
  moved_in: count,
  gone: Schema.Boolean,
  made_by: Schema.NullOr(Schema.String),
  first_from: Schema.NullOr(Schema.String),
  searched_to: count,
  server: Schema.NullOr(Schema.String),
  server_number: count,
  server_live: Schema.Boolean,
  typing: Schema.Record(Schema.String, Typing),
  settled_on: Schema.NullOr(Schema.String),
  signature: Schema.Literals(['none', 'holds', 'ended']),
  uploaded: Schema.Boolean,
  role: countOrNull,
})
export type Artifact = typeof Artifact.Type

export const artifact = defineTable('artifact', {
  hold: {
    run: sql`select from artifact where id = ${given('id')} and (${given('everything')} or role_on(${given('id')}) is not null) for no key update`,
  },
  keepStill: {
    run: sql`select from artifact where id = ${given('id')} and (${given('everything')} or role_on(${given('id')}) is not null) for share`,
  },
  one: {
    gives: Artifact,
    run: sql`select id, workspace_id, type, folder_id, title, revision, restricted, moved_in, gone, made_by, first_from, searched_to, server, server_number, coalesce(server_until > now(), false) as server_live, typing, settled_on::text as settled_on, signature, original is not null as uploaded, mine.role from (select role_on(${given('id')}) as role offset 0) mine cross join lateral (select a.*, mine.role as of_one from artifact a where a.id = ${given('id')} offset 0) its`,
  },
  revisions: {
    gives: Schema.Struct({ id: Schema.String, revision: count, gone: Schema.Boolean }),
    run: sql`select id, revision, gone from artifact where id = any (${given('ids')}) order by id for share`,
  },
  saved: {
    run: sql`update artifact set revision = ${given('revision')}, changed_at = now(), server = ${given('server')}, server_number = ${given('number')}, server_until = now() + make_interval(secs => ${given('lease')}), settled_on = coalesce(${given('settled')}::date, settled_on) where id = ${given('id')} and revision = ${given('before')}`,
  },
  savedBeside: {
    run: sql`update artifact set revision = ${given('revision')}, changed_at = now(), settled_on = coalesce(${given('settled')}::date, settled_on) where id = ${given('id')} and revision = ${given('before')} and server_number = ${given('number')}`,
  },
  tellOwner: {
    gives: Schema.Record(Schema.String, Schema.Unknown),
    run: sql`select from pg_notify('office_files', ${given('file')})`,
  },
  typing: {
    run: sql`update artifact set typing = typing || jsonb_build_object(${given('hold')}::text, ${given('typing')}::text::jsonb) where id = ${given('id')} and server = ${given('server')}`,
  },
  renew: {
    run: sql`update artifact set server = ${given('server')}, server_until = now() + make_interval(secs => ${given('lease')}), server_number = case when server = ${given('server')} then server_number else server_number + 1 end, typing = case when server = ${given('server')} and server_until > now() then typing else '{}' end where id = ${given('id')} and (server is null or server = ${given('server')} or coalesce(server_until <= now(), true))`,
  },
  settled: { run: sql`update artifact set settled_on = ${given('on')}::date where id = ${given('id')}` },
  signatureEnded: {
    run: sql`update artifact set signature = 'ended' where id = ${given('id')} and signature = 'holds'`,
  },
  original: {
    gives: Schema.Struct({ original: Schema.NullOr(Schema.String), original_name: Schema.NullOr(Schema.String) }),
    run: sql`select original, original_name from artifact where id = ${given('id')}`,
  },
  came: {
    gives: Schema.Struct({
      original_name: Schema.NullOr(Schema.String),
      made_at: date,
      maker: Schema.NullOr(Schema.String),
    }),
    run: sql`select original_name, made_at, (select name from person where person.id = made_by) as maker from artifact where id = ${given('id')}`,
  },
  began: {
    run: sql`update artifact set settled_on = ${given('on')}::date, original = ${given('original')}, original_name = ${given('name')}, signature = ${given('signature')} where id = ${given('id')}`,
  },
  searched: {
    run: sql`update artifact set searched_to = ${given('revision')} where id = ${given('id')} and searched_to <= ${given('revision')}`,
  },
  notSearched: { run: sql`update artifact set searched_to = -1 where id = ${given('id')}` },
  anyRestricted: {
    gives: Schema.Struct({ any: Schema.Boolean }),
    run: sql`select exists (select from artifact where restricted and not gone) as any`,
  },
  restrict: { run: sql`update artifact set restricted = ${given('on')} where id = ${given('id')}` },
  toWorkspace: {
    run: sql`update artifact set workspace_id = ${given('workspace')}, folder_id = null, moved_in = 0 where id = ${given('id')}`,
  },
  madeIn: {
    gives: Schema.Struct({ id: Schema.String, title: Schema.String, revision: count, role: countOrNull }),
    run: sql`select id, title, revision, role_on(id) as role from artifact where made_in = ${given('request')} and not gone`,
  },
  longGone: {
    gives: Schema.Struct({ id: Schema.String, original: Schema.NullOr(Schema.String) }),
    run: sql`select id, original from artifact where gone and gone_at < now() - make_interval(days => ${given('days')}) order by id limit ${given('most')} for update skip locked`,
  },
  forget: { run: sql`delete from artifact where id = ${given('id')} and gone` },
})
