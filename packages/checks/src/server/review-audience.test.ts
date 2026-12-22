import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, joins, numberIn } from './test-office.ts'

it('P10 revalidates the audience across all reviewed files before a merge [cap:WORK-R4]', async () => {
  const files = await openFiles()
  const { office, acme, boss, mia, origin } = files
  try {
    const ben = await joins(office, acme, 'ben')
    const to = good(await office.settings.me(ben.key)).person.id
    const give = async (id: string, role: string) => {
      good(await boss.approve(await boss.do('share', { id, change: { kind: 'give', to, role } })))
    }
    const make = async (title: string) => idIn(await boss.do('create', { type: 'deck', title, in: acme.shared }))
    const source = await make('Budget details')
    await boss.edit(source, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Budget' },
      { edit: 'setNotes', slide: 'Slide 1', text: 'Travel allowance' },
    ])
    await give(source, 'viewer')
    const deck = await make('Summary')
    const sheet = await sheetWith(boss, 'Expenses', [[11]], acme.shared)
    const agent = overMcp(await agentOf(mia), origin)
    const draft = idIn(
      await agent.edit(sheet, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[13]] }], { draft: 'new' }),
      'draft',
    )
    await agent.edit(
      deck,
      [
        {
          edit: 'duplicateSlide',
          slide: 'Slide 1',
          from: { artifact: source, revision: numberIn(await agent.read(source)) },
        },
      ],
      { draft, baseRevision: 0 },
    )
    expect(await mia.lines(deck, { draft })).toEqual(['Budget', 'Travel allowance'])
    const review = idIn(await agent.do('fetch', { id: sheet, what: 'draft', draft }), 'review')
    const input = { id: sheet, draft, baseRevision: numberIn(await mia.read(sheet)), review }
    await give(deck, 'editor')
    const first = await agent.send('merge', { ...input, changeId: agent.changeId() })
    expect(isRefusal(first) ? first.refused : first['status']).toBe('not_allowed')
    expect(await cellsIn(boss, sheet, 'Sheet1!A1')).toEqual([[11]])
    expect(numberIn(await ben.read(deck))).toBe(0)
    await give(source, 'editor')
    expect(await agent.do('merge', input)).toMatchObject({ status: 'merged' })
    expect(await cellsIn(boss, sheet, 'Sheet1!A1')).toEqual([[13]])
    expect(await ben.lines(deck)).toEqual(['Budget', 'Travel allowance'])
  } finally {
    await files.close()
  }
}, 60_000)
