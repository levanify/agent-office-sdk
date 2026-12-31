import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { connectionHeader } from '@office/core'
import type { Office } from '@office/server'
import { Browser, type Page } from './browser.ts'
import { changing, goesLive, puts } from './live-person.ts'
import { company, joins, listIn, makePlace, openOffice, type Caller, type Company, type Place } from './test-office.ts'

describe('a request from the page that has the file open', () => {
  let place: Place, office: Office, acme: Company, ben: Caller, web: Browser
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    web = new Browser(`http://127.0.0.1:${(await office.listen({ port: 0 })).port}`)
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben', 'editor')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const asks = (
    who: Caller,
    name: string,
    input: Readonly<Record<string, unknown>>,
    connection?: string,
  ): Promise<Page> =>
    web.post(
      `/v1/${name}`,
      { changeId: who.changeId(), ...input },
      { ...who.shows, ...(connection === undefined ? {} : { [connectionHeader]: connection }) },
    )

  it('E04 is not stopped by the lock of its own page, and is by the lock of every other one', async () => {
    const id = await acme.boss.note('Own lock', ['a'], acme.shared),
      [line = ''] = listIn(await acme.boss.read(id), 'text', Schema.Struct({ id: Schema.String })).map((l) => l.id)
    const one = goesLive(office, acme.boss, id, 1),
      two = goesLive(office, ben, id, 1),
      [w1, w2] = [await one.next('welcome'), await two.next('welcome')]
    one.say(changing(1, 1, [puts(line, 'typed')]))
    const { change } = await one.next('changed')
    one.say({ kind: 'hold', turn: 1_000_000_001, place: line })
    await one.next('held')
    const undo = (who: Caller, connection?: string): Promise<Page> => asks(who, 'undo', { of: [change.id] }, connection)
    expect((await undo(acme.boss)).json).toMatchObject({ error: { refused: 'locked' } })
    expect((await undo(acme.boss, w2.connection)).json).toMatchObject({ error: { refused: 'locked' } })
    expect((await undo(ben, w1.connection)).json).toMatchObject({ error: { refused: 'locked' } })
    expect((await undo(acme.boss, w1.connection)).json).toMatchObject({ status: 'done' })
    expect((await one.next('changed')).change.session).toBe(w1.connection)
    expect(await acme.boss.lines(id)).toEqual(['a'])
  })
})
