import { joinedTypes } from '@office/server'
import { expect, it } from 'vitest'
import { cellsIn, sheetWith } from './changed-in-office.ts'
import { company, comesBack, good, idIn, joins, makePlace, numberIn, openOffice, type Caller } from './test-office.ts'

it('S13 restores separate account filters on one table after restart and follows sheet renames [cap:SH-22]', async () => {
  const types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))
  const place = await makePlace()
  let office = openOffice(place, { types })
  try {
    const team = await company(office, 'acme')
    const alex = await joins(office, team, 'alex', 'editor')
    const id = await sheetWith(
      team.boss,
      'Pipeline',
      [
        ['Team', 'Size', 'Rate'],
        ['East', 10, 4],
        ['Both', 8, 2],
        ['West', 7, 9],
      ],
      team.shared,
    )
    const target = 'Sheet1!A1:C4'
    await team.boss.edit(id, [{ edit: 'setTable', name: 'Orders', range: target }])
    const action = 'spreadsheet.filterView'
    const inspect = (who: Caller) =>
      who.send('session', { id, changeId: who.changeId(), command: { action, step: 'inspect' } })
    const initial = await inspect(alex)
    expect(initial).toMatchObject({
      status: 'active',
      sequence: 1,
      screen: { action, revision: 2, views: [], canUndo: false, canRedo: false },
    })
    const choose = (teamName: string) => ({ name: 'Mine', columns: [{ column: 'Team', values: [teamName, 'Both'] }] })
    for (const [who, region] of [
      [alex, 'West'],
      [team.boss, 'East'],
    ] as const) {
      const session = idIn(good(await inspect(who)), 'session')
      const command = { action, step: 'save', session, sequence: 1, revision: 2, place: 'Orders', view: choose(region) }
      const saved = await who.do('session', { id, command })
      expect(saved).toMatchObject({
        sequence: 2,
        screen: { revision: 2, views: [{ place: target, view: choose(region) }], canUndo: true, canRedo: false },
      })
    }
    await alex.edit(id, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[16]] }])
    await team.boss.edit(id, [
      { edit: 'setCells', at: 'Sheet1!C3', values: [[11]] },
      { edit: 'renameSheet', sheet: 'Sheet1', name: 'Revenue' },
    ])
    await office.close()
    office = openOffice(place, { types })
    const again = await comesBack(office, team, 'alex')
    if (!again) throw Error('Could not sign back in')
    const boss = team.boss.on(office)
    for (const [who, region] of [
      [again, 'West'],
      [boss, 'East'],
    ] as const) {
      const answer = good(await inspect(who))
      expect(answer).toMatchObject({
        screen: { revision: 4, views: [{ place: 'Revenue!A1:C4', view: choose(region) }] },
      })
      expect(numberIn(await who.do('fetch', { id, what: 'outline' }))).toBe(4)
      expect(await cellsIn(who, id, 'Revenue!A2:C4')).toEqual([
        ['East', 10, 4],
        ['Both', 16, 11],
        ['West', 7, 9],
      ])
    }
  } finally {
    await office.close()
    await place.drop()
  }
}, 120_000)
