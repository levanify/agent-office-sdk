import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from '../server/changed-in-office.ts'
import { agentOf, idIn, joins, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'
it('W01 L04 closes a live Word sheet on source revocation and denies reentry without exposing the changed model [cap:DO-42]', async () => {
  const site = await Site.open()
  try {
    const org = await site.found(),
      { boss, shared } = org
    const mia = await joins(site.office, org, 'mia', 'editor')
    const source = await sheetWith(
      boss,
      'Capacity',
      [
        ['Seats', 36],
        ['Return', '=B1*2'],
      ],
      shared,
    )
    const id = idIn(await boss.do('create', { type: 'document', title: 'Outlook', in: shared }))
    const range = 'Sheet1!A1:B2',
      sourceRevision = numberIn(await boss.read(source, { place: range }))
    const before = numberIn(
      await boss.edit(id, [{ edit: 'addTable', where: 'end', source: { artifact: source, range, sourceRevision } }]),
    )
    const reader = await agentOf(mia)
    const entry = await reader.read(id, { what: 'object', place: 'table 1 B2 paragraph 1' })
    const first = Schema.decodeUnknownSync(
      Schema.Struct({ objects: Schema.Tuple([Schema.Struct({ id: Schema.String, text: Schema.String })]) }),
    )(entry).objects[0]
    expect(first.text).toBe('72')
    const { page } = await site.as(mia, '/files/' + id + '?place=' + first.id, { width: 1600, height: 980 })
    const enter = page.getByRole('button', { name: 'Edit live sheet', exact: true })
    const frame = page.getByRole('region', { name: 'Live spreadsheet' }),
      wait = { timeout: 14000 }
    await enter.click(wait)
    await frame.getByRole('grid').waitFor(wait)
    await boss.approve(await boss.do('share', { id: source, change: { kind: 'restrict', on: true } }))
    const denied = frame.getByText(/Check your access/)
    await denied.waitFor(wait)
    await boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[97312]] }])
    for (const state of ['revoked', 'reopened']) {
      if (state === 'reopened') {
        await frame.getByRole('button', { name: 'Return to document', exact: true }).click(wait)
        await enter.click(wait)
        await denied.waitFor(wait)
      }
      expect(await frame.getByRole('grid').count()).toBe(0)
      expect(await frame.getByRole('button', { name: 'Update document table', exact: true }).count()).toBe(0)
      expect(await frame.innerText()).not.toMatch(/97312|194624/)
    }
    expect(numberIn(await boss.read(id))).toBe(before)
    expect((await reader.read(id, { what: 'object', place: 'table 1 B2' }))['objects']).toMatchObject([{ text: '72' }])
  } finally {
    await site.close()
  }
}, 120000)
