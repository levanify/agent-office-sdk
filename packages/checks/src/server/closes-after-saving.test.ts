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
