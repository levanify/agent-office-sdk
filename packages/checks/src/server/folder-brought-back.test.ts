import type { Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import {
  company,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const Item = Schema.Struct({ title: Schema.String })
describe('a folder that comes back from the bin', () => {
  let place: Place, office: Office, acme: Company, boss: Caller, ben: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
    boss = acme.boss
    ben = await joins(office, acme, 'ben', 'editor')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const inside = async (id: string): Promise<readonly string[]> =>
    listIn(await boss.do('fetch', { id, what: 'items' }), 'items', Item)
      .map(({ title }) => title)
      .sort()
  const folder = async (title: string, into = acme.shared): Promise<string> =>
    idIn(await boss.do('create', { type: 'folder', title, in: into }))
  const bins = async (id: string, who = boss): Promise<void> => {
    const asked = await who.do('delete', { id })
    if (asked['status'] !== 'done') good(await who.approve(asked))
  }
  const moves = (ids: readonly string[], to?: string, who = boss) =>
    who.edit(acme.shared, [{ edit: 'moveItems', ids, ...(to === undefined ? {} : { in: to }) }])

  it('G06 brings back a folder with the folders and files in it, where it was', async () => {
    const top = await folder('Whole'),
      middle = await folder('Middle', top)
    await boss.note('At the top', [1], top)
    const deep = await boss.note('Deep inside', ['kept'], middle)
    await bins(top)
    expect(await inside(acme.shared)).not.toContain('Whole')
    expect(await boss.tryEdit(deep, [{ edit: 'rename', title: 'Other' }])).toMatchObject({ refused: 'deleted' })
    await boss.do('restore', { id: top, baseRevision: 0 })
    expect([await inside(top), await inside(middle), await boss.lines(deep)]).toEqual([
      ['At the top', 'Middle'],
      ['Deep inside'],
      ['kept'],
    ])
  })
  it('G06 puts it at the top of the workspace when the folder around it is gone', async () => {
    const around = await folder('Around'),
      own = await folder('Orphan', around)
    await boss.note('Still here', [1], own)
    await bins(own)
    await bins(around)
    await boss.do('restore', { id: own, baseRevision: 0 })
    expect(await inside(acme.shared)).toEqual(expect.arrayContaining(['Orphan']))
    expect(await inside(acme.shared)).not.toContain('Around')
    expect(await inside(own)).toEqual(['Still here'])
  })
  it('G06 gives it another name when its name is used again, and mixes nothing', async () => {
    const first = await folder('Budget')
    await boss.note('Old', [1], first)
    await bins(first)
    const second = await folder('Budget')
    await boss.note('New', [1], second)
    await boss.do('restore', { id: first, baseRevision: 0 })
    expect((await inside(acme.shared)).filter((title) => title.startsWith('Budget'))).toEqual(['Budget', 'Budget (2)'])
    expect([await inside(first), await inside(second)]).toEqual([['Old'], ['New']])
  })
  it('G06 leaves files alone that were moved out before it went to the bin', async () => {
    const from = await folder('Emptied'),
      to = await folder('Kept'),
      file = await boss.note('Moved out', [1], from)
    await boss.note('Stayed', [1], from)
    await moves([file], to)
    await bins(from)
    expect(await inside(to)).toEqual(['Moved out'])
    await boss.do('restore', { id: from, baseRevision: 0 })
    expect([await inside(from), await inside(to)]).toEqual([['Stayed'], ['Moved out']])
  })
  it('G06 leaves a file where its owner has put it since', async () => {
    const from = await folder('Shared work'),
      own = await ben.note('From Ben', [1], from)
    await boss.note('From the boss', [1], from)
    await bins(from)
    await ben.do('restore', { id: own, baseRevision: 0 })
    const elsewhere = await folder('For Ben')
    await moves([own], elsewhere, ben)
    await boss.do('restore', { id: from, baseRevision: 0 })
    expect([await inside(from), await inside(elsewhere)]).toEqual([['From the boss'], ['From Ben']])
  })
})
