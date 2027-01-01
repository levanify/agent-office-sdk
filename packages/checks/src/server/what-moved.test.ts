import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest'
import type { Office } from '@office/server'
import { watches, type LivePerson } from './live-person.ts'
import {
  agentOf,
  company,
  whomOf,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  openOffice,
  isRemoved,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'
import { Schema } from 'effect'

describe('being told that files moved, without looking again', () => {
  let place: Place, office: Office, other: Office, acme: Company, ben: Caller, eve: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    other = openOffice(place, { leaseSeconds: 1 })
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben', 'editor')
    eve = await joins(office, acme, 'eve')
  }, 60_000)
  afterAll(async () => {
    await other.close()
    await office.close()
    await place.drop()
  })
  const told = (person: LivePerson): readonly (readonly string[])[] =>
    person.heard.flatMap((message) => (message.kind === 'files' ? [message.workspaces] : []))
  const hears = (person: LivePerson, times = 1): Promise<void> =>
    vi.waitFor(
      () => {
        expect(told(person).length).toBeGreaterThanOrEqual(times)
      },
      { timeout: 5_000, interval: 20 },
    )
  const share = async (id: string, change: Readonly<Record<string, unknown>>): Promise<void> => {
    const asked = good(await acme.boss.send('share', { id, change, changeId: acme.boss.changeId() }))
    if (asked['status'] === 'waiting_for_approval') good(await acme.boss.approve(asked))
  }
  const ownFiles = async (who: Caller): Promise<string> => good(await office.settings.me(who.key)).myFiles

  it('G07 tells two people at once when an agent of one of them makes, names, moves and removes something, with no file open', async () => {
    const agent = await agentOf(ben),
      one = await watches(office, acme.boss),
      two = await watches(office, ben)
    const folder = idIn(await agent.do('create', { type: 'folder', title: 'Made by an agent', in: acme.shared }))
    await Promise.all([hears(one), hears(two)])
    const id = await agent.note('New', [], acme.shared)
    await Promise.all([hears(one, 2), hears(two, 2)])
    await agent.edit(acme.shared, [{ edit: 'moveItems', ids: [id], in: folder }])
    await Promise.all([hears(one, 3), hears(two, 3)])
    await agent.edit(id, [{ edit: 'rename', title: 'Newer' }])
    await Promise.all([hears(one, 4), hears(two, 4)])
    good(await ben.approve(await ben.send('delete', { id, changeId: ben.changeId() })))
    await Promise.all([hears(one, 5), hears(two, 5)])
    expect(new Set([...told(one), ...told(two)].flat())).toEqual(new Set([acme.shared]))
    expect(JSON.stringify([...one.heard, ...two.heard])).not.toMatch(/New|Made by/)
    one.leave()
    two.leave()
  })
  it('P04 P11 tells nobody about a place they may not see, or about a file kept from them in a place they may', async () => {
    const [his, hers] = [await ownFiles(ben), await ownFiles(eve)],
      without = await watches(office, eve),
      editor = await watches(office, ben)
    const secret = await acme.boss.note('Only for me', [], acme.shared)
    await hears(editor)
    await share(secret, { kind: 'restrict', on: true })
    await hears(editor, 2)
    const { length } = told(editor)
    await acme.boss.edit(secret, [{ edit: 'rename', title: 'Still only for me' }])
    await ben.note('His own', [], his)
    await hears(editor, length + 1)
    expect(told(editor).slice(length)).toEqual([[his]])
    await eve.note('Hers', [], hers)
    await hears(without)
    expect(told(without)).toEqual([[hers]])
    without.leave()
    editor.leave()
  })
  it('P11 tells a person that something was shared with them, and later taken away, and names no workspace of others', async () => {
    const id = await acme.boss.note('For Eve', [], acme.shared),
      her = await watches(office, eve)
    const shared = async (): Promise<readonly string[]> =>
      listIn(
        await eve.do('fetch', { id: await ownFiles(eve), what: 'items', place: 'shared' }),
        'items',
        Schema.Struct({ title: Schema.String }),
      ).map((item) => item.title)
    await share(id, { kind: 'give', to: whomOf(acme, 'eve'), role: 'viewer' })
    await hears(her)
    expect(await shared()).toContain('For Eve')
    await acme.boss.edit(id, [{ edit: 'rename', title: 'For Eve, again' }])
    await hears(her, 2)
    await share(id, { kind: 'remove', from: whomOf(acme, 'eve') })
    await hears(her, 3)
    expect(await shared()).toEqual([])
    expect(told(her)).toEqual([[], [], []])
    her.leave()
  })
  it('G07 tells people on another server of the same database too', async () => {
    const far = await watches(other, ben.on(other))
    await acme.boss.note('From the first server', [], acme.shared)
    await hears(far)
    expect(told(far)).toEqual([[acme.shared]])
    far.leave()
  })
  it('R07 says one thing for many changes at once, and nothing when nothing changed', async () => {
    const person = await watches(office, ben),
      before = office.rooms.connections
    for (const name of ['a', 'b', 'c', 'd', 'e', 'f'])
      await acme.boss.do('create', { type: 'folder', title: name, in: acme.shared })
    await hears(person)
    await office.rooms.checkAll()
    expect(told(person).length).toBeLessThan(4)
    const { length } = told(person)
    await office.rooms.checkAll()
    await acme.boss.do('search', {})
    expect(told(person)).toHaveLength(length)
    person.leave()
    expect(office.rooms.connections).toBe(before - 1)
  })
  it('P01 stops telling a person whose session has ended', async () => {
    const gone = await joins(office, acme, 'gus', 'viewer'),
      person = await watches(office, gone)
    await isRemoved(acme.boss, gone)
    expect((await person.next('closed')).why).toBe('no_access')
  })
})
