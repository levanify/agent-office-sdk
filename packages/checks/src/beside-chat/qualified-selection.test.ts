import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { cellsIn } from '../server/changed-in-office.ts'
import { holderOf, idIn, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U05 reads cells and renames a chart on a worksheet named like a drawing [cap:CHAT-INSPECT] [cap:CHAT-EDIT]', async () => {
  const site = await Site.open()
  try {
    await site.found()
    const plans = [
      { reply: 'Nine' },
      { reply: 'Adjusted', changes: [{ index: 0, value: 12 }] },
      { reply: 'Labeled', changes: [{ index: 0, value: 'New title' }] },
    ]
    const inputs: object[] = []
    const address = await site.chat('', undefined, (request) => {
      const text = JSON.stringify(plans[inputs.length])
      inputs.push(request)
      return Promise.resolve(
        Response.json({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text }] }] }),
      )
    })
    const headers = { origin: address, 'content-type': 'application/json' }
    const token = await fetch(address + '/office-token', { method: 'POST', headers })
    const owner = holderOf(site.office, await token.text())
    const file = idIn(await owner.do('create', { type: 'spreadsheet', title: 'Planning' }))
    const revision = numberIn(
      await owner.edit(file, [
        { edit: 'renameSheet', sheet: 'Sheet1', name: 'g_forecast' },
        {
          edit: 'setCells',
          at: 'g_forecast!A1',
          values: [
            ['Category', 'Value'],
            ['First', 9, 'Unrelated'],
            ['Second', 5],
          ],
        },
        {
          edit: 'addChart',
          on: 'g_forecast!A6',
          kind: 'column',
          title: 'Prior title',
          data: { range: 'g_forecast!A1:B3', seriesIn: 'columns' },
        },
      ]),
    )
    const ask = async (mode: string, place: string, base: number, text: string) => {
      const body = JSON.stringify({ mode, text, selection: { file, place, revision: base } })
      const response = await fetch(address + '/chat', { method: 'POST', headers, body })
      return (await response.text())
        .trim()
        .split('\n')
        .map((line) => Schema.decodeUnknownSync(Schema.Struct({ kind: Schema.String }))(JSON.parse(line)).kind)
    }
    expect(await cellsIn(owner, file, 'g_forecast!B2')).toEqual([[9]])
    expect(await ask('read', 'g_forecast!B2', revision, 'What is the value?')).toEqual(['request', 'text'])
    expect(JSON.stringify(inputs[0])).not.toMatch(/Unrelated|Prior title|g_forecast/)
    expect(await ask('edit', 'g_forecast!B2', revision, 'Replace it with 12')).toEqual(['request', 'file', 'text'])
    const chart = 'g_forecast!Chart 1'
    expect(await ask('edit', chart, revision + 1, 'Set the title to New title')).toEqual(['request', 'file', 'text'])
    const outline = await owner.do('fetch', { id: file, what: 'outline', place: chart })
    expect(numberIn(outline)).toBe(revision + 2)
    const [item] = Schema.decodeUnknownSync(Schema.Tuple([Schema.Struct({ title: Schema.String })]))(outline['outline'])
    expect(item.title).toContain('New title')
    expect(await cellsIn(owner, file, 'g_forecast!B2:C2')).toEqual([[12, 'Unrelated']])
    expect(inputs).toHaveLength(3)
  } finally {
    await site.close()
  }
}, 90_000)
