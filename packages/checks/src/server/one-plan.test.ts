import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { loadFonts } from '@office/draw'
import { spreadsheets, type Office, type Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { company, good, idIn, joins, makePlace, numberIn, openOffice, type Caller, type Company, type Place } from './test-office.ts'

type Edit = Readonly<Record<string, unknown>>
interface Situation { readonly says: string; readonly one: Edit; readonly other: Edit; readonly asks: boolean }
const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const type = (at: string, value: string | number): Edit => ({ edit: 'setCells', at: `Plan!${at}`, values: [[value]] }), remove = (row: number): Edit => ({ edit: 'deleteRows', rows: `Plan!${row}:${row}` })
const perPerson: Edit = { edit: 'insertRows', before: 'Plan!10', values: [['Cost of one', null, '=C9/C16']] }
const situations: readonly Situation[] = [
  { says: 'K22 a row with a formula that uses Staff, and the row Staff is deleted', one: perPerson, other: remove(16), asks: true },
  { says: 'K22 a row with a formula that uses Staff, and another row is deleted', one: perPerson, other: remove(17), asks: false },
  { says: 'K23 a row with a formula that uses Staff, and the heading of the year above it changes', one: perPerson, other: type('C15', 'FY27'), asks: true },
  { says: 'K24 a number in the row EMEA, and the row becomes APAC', one: type('C3', 5), other: type('A3', 'APAC'), asks: true },
  { says: 'K24 a number in the row EMEA, and another row gets a new name', one: type('C3', 5), other: type('A4', 'Americas'), asks: false },
  { says: 'K25 a number under a unit, and the row with the unit is deleted', one: type('C3', 5), other: remove(1), asks: true },
  { says: 'K25 a number under a heading, and the row with the headings is deleted', one: type('C3', 5), other: remove(2), asks: true },
]
describe('two people change one plan on the real server', () => {
  let place: Place, office: Office, acme: Company, ben: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, { types: [spreadsheets(await loadFonts((file) => readFile(new URL(file, fontFolder))))] })
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben', 'editor')
  }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })
  const plan = async (title: string): Promise<string> => {
    const id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title, in: acme.shared })), outline = await acme.boss.do('fetch', { id, what: 'outline' })
    const rows = [['Revenue, $ in millions', null, null], ['Region', 'FY25', 'FY26'], ['EMEA', 100, 110], ['AMER', 200, 230], [null, null, null], [null, null, null], ['Revenue', '=SUM(B3:B6)', '=SUM(C3:C6)'], ['Cost of sales', 40, 45], ['Operating cost', 60, 66], [null, null, null], ['Costs', '=SUM(B8:B10)', '=SUM(C8:C10)'], ['Profit', '=B7-B11', '=C7-C11'], [null, null, null], ['Headcount', null, null], ['Team', 'FY25', 'FY26'], ['Staff', 12, 14], ['Sites', 3, 3], ['People', '=SUM(B16:B17)', '=SUM(C16:C17)']]
    const first = /"place":"([^"]+)"/.exec(JSON.stringify(outline['outline']))?.[1]?.split('!')[0] ?? 'Sheet1'
    await acme.boss.edit(id, [{ edit: 'renameSheet', sheet: first, name: 'Plan' }, { edit: 'setCells', at: 'Plan!A1', values: rows }])
    return id
  }
  const from = (look: Reply): Edit => ({ request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: numberIn(look) })
  for (const { says, one, other, asks } of situations) for (const [first, second, order] of [[one, other, ''], [other, one, ', the other way round']] as const) {
    it(`${says}${order}`, async () => {
      const id = await plan(`${says}${order}`), look = await ben.do('fetch', { id, what: 'outline' }), draft = idIn(good(await ben.send('edit', { id, ...from(look), draft: 'new', edits: [second], changeId: ben.changeId() })), 'draft')
      await acme.boss.edit(id, [first])
      const live = await ben.send('edit', { id, ...from(look), edits: [second], changeId: ben.changeId() })
      expect(isRefusal(live) ? ['changed_since', 'deleted'].includes(live.refused) : live['status']).toBe(asks ? true : 'done')
      if (asks) expect(await ben.send('merge', { id, draft, baseRevision: numberIn(look), changeId: ben.changeId() })).toMatchObject({ status: 'needs_review' })
    })
  }
})
