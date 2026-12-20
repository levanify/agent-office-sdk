import { readFile, rename, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { catchUp } from '@office/server'
import { company, good, joins, makePlace, openOffice } from './test-office.ts'

it('V10 commits the external revocation with notices disabled and rolls back when the record cannot be written [cap:WORK-H4]', async () => {
  const place = await makePlace()
  try {
    const { owner, ask } = place.database, name = new URL(owner).pathname.slice(1)
    if (!/^test_[a-f0-9]{12}$/.test(name)) throw new Error('Expected a disposable database')
    await ask(`alter database "${name}" set client_min_messages to warning`)
    const folder = join(place.folder, 'record'), outside = { list: join(folder, 'taken-away.txt'), number: join(place.folder, 'last') }
    await catchUp(owner, outside)
    const office = openOffice(place, { outside })
    try {
      const team = await company(office, 'acme'), member = await joins(office, team, 'ben', 'editor')
      const person = good(await office.settings.me(member.key)).person.id
      good(await office.settings.removePerson(team.boss.key, person))
      expect(await ask('select count(*)::int as pending from taken_away')).toEqual([{ pending: 0 }])
      const record = await readFile(outside.list, 'utf8')
      expect(record).toContain('"what":"left"')
      expect(record).toContain(person)
      expect(await ask('select outside_number::int as position from installation')).toEqual([{ position: record.trim().split('\n').length }])
      const next = await joins(office, team, 'eve', 'editor')
      const stays = good(await office.settings.me(next.key)).person.id
      await rename(folder, folder + '-saved')
      await writeFile(folder, 'unavailable')
      await expect(office.settings.removePerson(team.boss.key, stays)).rejects.toMatchObject({ code: 'ENOTDIR' })
      expect(good(await office.settings.me(next.key)).person.id).toBe(stays)
      expect(await ask('select count(*)::int as pending from taken_away')).toEqual([{ pending: 0 }])
      expect(await readFile(join(folder + '-saved', 'taken-away.txt'), 'utf8')).toBe(record)
      await office.care.clean()
      expect(await ask("select distinct usename, application_name from pg_stat_activity where datname = current_database() and usename in ('office_app', 'office_door', 'office_work') and application_name in ('office-app', 'office-door', 'office-work') order by usename")).toEqual([
        { usename: 'office_app', application_name: 'office-app' },
        { usename: 'office_door', application_name: 'office-door' },
        { usename: 'office_work', application_name: 'office-work' },
      ])
    } finally { await office.close() }
  } finally { await place.drop() }
}, 60_000)
