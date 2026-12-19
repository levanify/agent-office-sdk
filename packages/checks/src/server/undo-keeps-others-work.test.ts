import { joinedTypes, type Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { company, idIn, joins, makePlace, openOffice, type Caller, type Company, type Place } from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
describe('taking back something new that another person has worked in', () => {
  let place: Place, office: Office, acme: Company, mia: Caller
  beforeAll(async () => { place = await makePlace(); office = openOffice(place, { types: await joinedTypes(fontFolder) }); acme = await company(office, 'acme'); mia = await joins(office, acme, 'mia', 'editor') }, 120_000)
  afterAll(async () => { await office.close(); await place.drop() })
  const undoes = (who: Caller, of: string) => who.send('undo', { of: [of], changeId: who.changeId() })

  it.each([
    ['rows', { edit: 'insertRows', before: 'Sheet1!2', count: 2 }, { edit: 'setCells', at: 'Sheet1!A2', values: [['Mia was here']] }],
    ['a sheet', { edit: 'addSheet', name: 'Plan' }, { edit: 'setCells', at: 'Plan!A1', values: [['Mia was here']] }],
    ['a table', { edit: 'setTable', name: 'Plan', range: 'Sheet1!A1:B3' }, { edit: 'setCells', at: 'Sheet1!D1', values: [['Mia was here', '=ROWS(Plan)']] }],
    ['a name', { edit: 'setName', name: 'Plan', means: 'Sheet1!B2' }, { edit: 'setCells', at: 'Sheet1!D1', values: [['Mia was here', '=Plan*2']] }],
  ])('A10 E03 asks through the server before %s of one person go with the work of another', async (_says, mine, theirs) => {
    const { boss } = acme, id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Model', in: acme.shared }))
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Line', 'Value'], ['Rent', 10], ['Cloud', 30]] }])
    const made = idIn(await boss.edit(id, [mine]), 'change')
    await mia.edit(id, [theirs])
    expect(await undoes(boss, made)).toMatchObject({ status: 'needs_review' })
    expect(JSON.stringify(await boss.do('fetch', { id, what: 'search', query: 'Mia was here' }))).toContain('Mia was here!'.slice(0, -1))
  }, 60_000)
})
