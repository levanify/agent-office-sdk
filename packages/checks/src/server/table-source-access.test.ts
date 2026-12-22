import { readDeck, valueAt } from '@office/deck'
import { expect, it } from 'vitest'
import { given, openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { agentOf, idIn } from './test-office.ts'

it('L01 refuses a private model for a shared deck editor without disclosing or changing cells [cap:SL-33]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, origin, mia } = files
    const editor = overHttp(await agentOf(mia), origin).caller
    const model = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Private budget' }))
    await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Limited', 99002]] }])
    const deck = idIn(await boss.do('create', { type: 'deck', title: 'Team report', in: acme.shared }))
    const table = 'Slide 1/Plan'
    await editor.edit(deck, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await editor.edit(deck, [
      {
        edit: 'addTable',
        slide: 'Slide 1',
        name: 'Plan',
        position: { x: 20, y: 20, width: 340 },
        content: [['Public', '25']],
      },
    ])
    const initial = (await editor.do('fetch', { id: deck, what: 'outline' }))['revision']
    const reply = await editor.tryEdit(deck, [
      { edit: 'setTableCells', table, cells: 'all', source: { artifact: model, range: 'Sheet1!A1:B1' } },
    ])
    expect(reply).toHaveProperty('refused')
    expect(JSON.stringify(reply)).not.toMatch(/Limited|99002|Private budget/)
    expect((await editor.do('fetch', { id: deck, what: 'outline' }))['revision']).toBe(initial)
    const opened = readDeck(await given(boss, deck)).deck
    expect(valueAt(opened, table)?.shown).toEqual([['Public', '25']])
    expect(opened.margin.links).toHaveLength(0)
  } finally {
    await files.close()
  }
}, 90000)
