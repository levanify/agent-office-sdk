import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'

export const UploadRow = z
  .object({
    id: z.string(),
    name: z.string(),
    size: count,
    usable: z.boolean(),
    arrived: z.boolean(),
    path: z.string().nullable(),
  })
  .readonly()
export type UploadRow = z.infer<typeof UploadRow>
export const upload = defineTable('upload', {
  add: {
    run: sql`insert into upload (id, name, size, key_print) values (${given('id')}, ${given('name')}, ${given('size')}, ${given('print')})`,
  },
  one: {
    gives: UploadRow,
    run: sql`select id, name, size, ends_at > now() and arrived_at is null as usable, arrived_at is not null as arrived, path from upload where id = ${given('id')}`,
  },
  byKey: {
    gives: UploadRow,
    run: sql`select id, name, size, ends_at > now() and arrived_at is null as usable, arrived_at is not null as arrived, path from upload where id = ${given('id')} and key_print = ${given('print')} for update`,
  },
  renew: {
    run: sql`update upload set key_print = ${given('print')}, session_id = my_session(), ends_at = now() + interval '10 minutes' where id = ${given('id')} and arrived_at is null`,
  },
  forget: {
    gives: z.object({ path: z.string().nullable() }),
    run: sql`delete from upload where coalesce(arrived_at + interval '1 day', ends_at + interval '1 hour') < now() returning path`,
  },
  opened: {
    run: sql`update upload set path = ${given('path')}, size = ${given('size')}, session_id = my_session() where id = ${given('id')} and path = ${given('locked')}`,
  },
  arrived: {
    run: sql`update upload set arrived_at = now(), path = ${given('path')} where id = ${given('id')} and arrived_at is null`,
  },
})
