import { expect, it } from 'vitest'
import { makePlace, openOffice } from './test-office.ts'

it('V04 shuts down during notification startup without reporting its own disconnect [cap:WORK-H4]', async () => {
  const place = await makePlace(),
    reports: unknown[] = []
  try {
    for (let i = 0; i < 32; i++) {
      const office = openOffice(place, { report: (error) => reports.push(error) })
      try {
        await office.listen({ port: 0 })
      } finally {
        await office.close()
      }
      expect(office.rooms.isDeaf()).toBe(true)
    }
    await expect
      .poll(() =>
        place.database.ask(
          "select pid from pg_stat_activity where datname = current_database() and application_name = 'office-news'",
        ),
      )
      .toEqual([])
    expect(reports).toEqual([])
  } finally {
    await place.drop()
  }
}, 60_000)
