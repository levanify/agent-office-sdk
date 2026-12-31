import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { date } from '@office/core'
import { makePlace } from './test-office.ts'

it('V05 identifies isolated PostgreSQL sessions and preserves bound values and failure codes [cap:WORK-H4]', async () => {
  const place = await makePlace()
  try {
    const { ask } = place.database
    const when = new Date('2026-12-19T02:03:04.005Z')
    const values = ['one, two', "it's twenty", '三']
    const rows = await ask(
      "select current_setting('application_name') as client, $1::text[] as labels, $2::bytea as bytes, $3::timestamptz as instant, $4::int as absent",
      [values, Uint8Array.of(1, 0, 255), when, null],
    )
    const result = Schema.decodeUnknownSync(
      Schema.Struct({
        client: Schema.String,
        labels: Schema.Array(Schema.String),
        bytes: Schema.instanceOf(Uint8Array),
        instant: date,
        absent: Schema.Null,
      }),
    )(rows[0])
    expect(result.labels).toEqual(values)
    expect([...result.bytes]).toEqual([1, 0, 255])
    expect(result.instant).toEqual(when)
    expect(result.client).toBe('office-verification')
    await expect(ask('select 1 / $1::int', [0])).rejects.toMatchObject({ code: '22012' })
    expect(await ask('select $1::int as value', [42])).toEqual([{ value: 42 }])
    expect(
      await ask(
        "select count(*)::int as active from pg_stat_activity where datname = current_database() and application_name = 'office-maintenance'",
      ),
    ).toEqual([{ active: 0 }])
  } finally {
    await place.drop()
  }
}, 60_000)
