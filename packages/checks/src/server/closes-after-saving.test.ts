import { afterAll, beforeAll, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { company, idIn, makePlace, numberIn, openOffice, type Place } from './test-office.ts'

let place: Place
beforeAll(async () => {
  place = await makePlace()
})
afterAll(async () => {
  await place.drop()
})

it('V01 saves three changes that had begun when a program closes the office, also when it closes it twice', async () => {
  const office = openOffice(place),
    acme = await company(office, 'acme'),
    ids = await Promise.all(['A', 'B', 'C'].map((title) => acme.boss.note(title, ['a'], acme.shared))),
    looks = await Promise.all(ids.map((id) => acme.boss.do('fetch', { id, what: 'outline' }))),
    changes = looks.map((look) =>
      acme.boss.send('edit', {
        id: idIn(look),
        changeId: acme.boss.changeId(),
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
        baseRevision: numberIn(look),
        edits: [{ edit: 'rename', title: `${idIn(look)} now` }],
      }),
    )
  await Promise.resolve()
  const closed = Promise.all([office.close(), office.close()])
  expect((await Promise.all(changes)).filter(isRefusal)).toEqual([])
  await closed
  const next = openOffice(place)
  try {
    const titles = await Promise.all(
      ids.map(async (id) => (await acme.boss.on(next).do('fetch', { id, what: 'outline' }))['title']),
    )
    expect(titles).toEqual(ids.map((id) => `${id} now`))
  } finally {
    await next.close()
  }
})

it('V01 tells the program when a part of the office cannot close, and still closes the database', async () => {
  const connections = () =>
    place.database.ask(
      "select application_name from pg_stat_activity where datname = current_database() and application_name like 'office-%' and application_name <> 'office-verification'",
    )
  const office = openOffice(place, {
    workshop: {
      run: () => Promise.reject(new Error('This workshop does nothing')),
      close: () => Promise.reject(new Error('The workshop does not close')),
    },
  })
  await company(office, 'closing')
  expect(await connections()).not.toEqual([])
  await expect(office.close()).rejects.toThrow('The workshop does not close')
  await expect.poll(connections).toEqual([])
})
