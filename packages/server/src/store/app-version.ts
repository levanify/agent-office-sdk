import { Schema } from 'effect'
import { defineTable, given, sql } from './db/table.ts'

export const appVersion = defineTable('app_version', {
  keep: {
    run: sql`insert into app_version (app, version) values (${given('app')}, ${given('version')}) on conflict do nothing`,
  },
  one: {
    gives: Schema.Struct({ version: Schema.String }),
    run: sql`select version from app_version where app = ${given('app')}`,
  },
})
