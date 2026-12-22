import { sheet } from '@office/sheet'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { goesLive } from './live-person.ts'
import { agentOf, good, joins, type Caller } from './test-office.ts'

async function grants(origin: string, id: string, who: Caller) {
  const response = await fetch(origin + '/v1/files/' + id + '/snapshot', {
    headers: { authorization: 'Bearer ' + who.key },
  })
  expect(response.status).toBe(200)
  const snapshot = sheet.open(new Uint8Array(await response.arrayBuffer()))
  return snapshot.sheets[0]?.parts.rangePolicies?.map((rule) => rule.grants)
}
it('P10 P05 projects private grants by recipient and refreshes the live view on a membership change [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme, office, origin } = files
    const guest = await joins(office, acme, 'guest', 'commenter')
    const peer = await joins(office, acme, 'peer', 'editor')
    const people = [mia, guest, peer]
    const ids = await Promise.all(people.map(async (person) => good(await office.settings.me(person.key)).person.id))
    const id = await sheetWith(boss, 'Private', [[1, 2]], acme.shared)
    const rule = { edit: 'rangePolicy', range: 'Sheet1!B1', grants: ids }
    await boss.edit(id, [rule])
    expect(await grants(origin, id, boss)).toEqual([ids])
    expect(await grants(origin, id, mia)).toEqual([[ids[0]]])
    expect(await grants(origin, id, guest)).toEqual([[]])
    expect(await grants(origin, id, await agentOf(boss))).toEqual([[]])
    expect(await grants(origin, id, await agentOf(peer, true))).toEqual([[]])
    const live = goesLive(office, mia, id, 2)
    try {
      expect((await live.next('welcome')).reload).toBe(false)
      await boss.edit(id, [{ ...rule, grants: [ids[2]] }])
      const event = await live.untilHeard((messages) =>
        messages.find((m) => m.kind === 'closed' || m.kind === 'changed'),
      )
      expect(event).toMatchObject({ kind: 'closed', why: 'restored' })
      expect(await grants(origin, id, mia)).toEqual([[]])
    } finally {
      live.leave()
    }
  } finally {
    await files.close()
  }
}, 120000)

it('P10 S18 refuses a protected workbook copy that would promote the recipient to owner [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme } = files
    const id = await sheetWith(boss, 'Forms', [[9]], acme.shared)
    const rule = { edit: 'rangePolicy', range: 'Sheet1!A1', grants: [] }
    await boss.edit(id, [rule])
    const copy = () =>
      mia.send('create', {
        type: 'spreadsheet',
        title: 'Owned copy',
        from: id,
        in: acme.shared,
        changeId: mia.changeId(),
      })
    expect(await copy()).toHaveProperty('refused', 'not_allowed')
    await boss.edit(id, [{ ...rule, grants: null }])
    expect(await copy()).toHaveProperty('status', 'done')
  } finally {
    await files.close()
  }
}, 120000)
