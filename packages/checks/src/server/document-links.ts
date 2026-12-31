import { expect } from 'vitest'
import { Schema } from 'effect'
import { good, idIn, type Caller, type Company } from './test-office.ts'
import { send } from './reading-artifacts.ts'
export const report = async (acme: Company, who: Caller, title: string): Promise<string> => {
  const id = idIn(await who.do('create', { type: 'document', title, in: acme.shared }))
  await who.edit(id, [
    {
      edit: 'insertBlocks',
      where: 'start',
      blocks: [
        { paragraph: 'Results', named: 'Heading 1' },
        { paragraph: 'Revenue grew 12% this year.' },
        {
          table: {
            content: [
              ['USD million', '2026'],
              ['Retail', '48.2'],
            ],
          },
        },
        { paragraph: 'Outlook', named: 'Heading 1' },
        { paragraph: 'Nothing changes.' },
      ],
    },
  ])
  return id
}
export async function judgeDocumentLinks(acme: Company): Promise<void> {
  const source = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Two numbers', in: acme.shared })),
    id = await report(acme, acme.boss, 'Three links')
  await acme.boss.edit(source, [
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['', 'One', 'Two'],
        ['2024', 10, 20],
        ['2025', 11, 21],
      ],
    },
  ])
  const number = (address: string): unknown => ({ linked: { artifact: source, address } }),
    series = (column: string) => ({ name: `=Sheet1!${column}1`, values: `Sheet1!${column}2:${column}3` })
  good(
    await send(acme.boss, id, await acme.boss.read(id), [
      {
        edit: 'insertBlocks',
        where: 'start',
        blocks: [{ paragraph: [{ text: 'First ' }, number('Sheet1!B3'), { text: ' and then ' }, number('Sheet1!C3')] }],
      },
      {
        edit: 'addChart',
        where: 'end',
        kind: 'column',
        name: 'Both',
        data: { artifact: source, labels: 'Sheet1!A2:A3', series: [series('B'), series('C')] },
      },
    ]),
  )
  const states = async (): Promise<readonly string[]> =>
    Schema.decodeUnknownSync(
      Schema.Array(Schema.Struct({ place: Schema.String, from: Schema.String, state: Schema.String })),
    )((await acme.boss.do('fetch', { id, what: 'trace' }))['sources'])
      .filter((s) => s.from.includes('Two numbers'))
      .map((s) => `${s.place}: ${s.from.split(' in ')[0] ?? ''} ${s.state}`)
      .sort()
  expect((await states()).filter((s) => s.startsWith('paragraph'))).toEqual([
    'paragraph 1/link 1: Sheet1!B3 current',
    'paragraph 1/link 2: Sheet1!C3 current',
  ])
  await acme.boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!C3', values: [[99]] }])
  await expect
    .poll(async () => (await states()).filter((s) => s.startsWith('paragraph')), { timeout: 10_000 })
    .toEqual(['paragraph 1/link 1: Sheet1!B3 current', 'paragraph 1/link 2: Sheet1!C3 changed'])
  const ofChart = (await states()).filter((s) => s.startsWith('chart'))
  expect([ofChart.some((s) => s.includes('C2:C3 changed')), ofChart.some((s) => s.includes('B2:B3 current'))]).toEqual([
    true,
    true,
  ])
  good(await acme.boss.edit(id, [{ edit: 'removeLink', at: 'paragraph 1/link 1' }]))
  expect((await states()).filter((s) => s.startsWith('paragraph'))).toEqual(['paragraph 1/link 1: Sheet1!C3 changed'])
}
