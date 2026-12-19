import { expect, it } from 'vitest'
import { OfficePackage } from '@office/ooxml'
import { cellsIn, clashesIn, given, merges, openFiles, sendBack, sheetWith, textsOf } from './changed-in-office.ts'
import { good, idIn, numberIn } from './test-office.ts'

it('E09 L05 S11 reviews a quarterly pivot, chart and two linked reports together, publishes once and undoes the publication', async () => {
  const files = await openFiles(), { boss, mia, acme } = files
  try {
    const sales = [11, 12, 13, 21, 22, 23], total = sales.reduce((a, b) => a + b, 0) + 5
    const model = await sheetWith(boss, 'Regional model', [['Region', 'Quarter', 'Sales'], ...sales.map((v, i) => [i < 3 ? 'East' : 'West', 'Q' + (i % 3 + 1), v])], acme.shared)
    await boss.edit(model, [{ edit: 'setTable', range: 'Sheet1!A1:C7', name: 'Deals' }])
    const deck = idIn(await boss.do('create', { type: 'deck', title: 'Quarterly slides', in: acme.shared }))
    const memo = idIn(await boss.do('create', { type: 'document', title: 'Memo', in: acme.shared }))
    await boss.edit(deck, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Sales TOTAL' }])
    await boss.edit(memo, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Quarterly sales TOTAL' }] }])
    const draft = idIn(await boss.edit(model, [
      { edit: 'setCells', at: 'Sheet1!C2', values: [[16]] },
      { edit: 'setPivot', at: 'Sheet1!F1', source: 'Deals', rows: 'Region', columns: 'Quarter', values: 'Sales' },
      { edit: 'addChart', on: 'Sheet1!F8', kind: 'column', title: 'Revenue', data: { range: 'Sheet1!F2:I4' } },
    ], { draft: 'new' }), 'draft')
    const link = (at: string) => ({ edit: 'linkTo', at, part: { find: 'TOTAL' }, artifact: model, address: 'Sheet1!J5' })
    await boss.edit(deck, [link('Slide 1/Title 1')], { draft, baseRevision: 0 })
    await boss.edit(memo, [link('paragraph 1')], { draft, baseRevision: 0 })
    expect(await cellsIn(boss, model, 'Sheet1!J5', { draft })).toEqual([[total]])
    expect(await textsOf(boss, deck, { draft })).toContain('Sales ' + total)
    expect(await textsOf(boss, memo, { draft })).toContain('Quarterly sales ' + total)
    expect(await textsOf(mia, deck)).toContain('Sales TOTAL')
    await mia.edit(model, [{ edit: 'setCells', at: 'Sheet1!C2', values: [[18]] }])
    expect(await merges(boss, model, draft)).toMatchObject({ status: 'needs_review' })
    const filesIn = [model, deck, memo]
    for (let round = 0; round < 5; round++) {
      const open = (await Promise.all(filesIn.map((id) => clashesIn(boss, id, draft)))).flat().filter((item) => item.choice === undefined)
      if (open.length === 0) break
      await boss.do('decide', { id: draft, decisions: open.map((item) => ({ item: item.item, choice: 'draft' })) })
    }
    const reviewed = await boss.do('fetch', { id: model, what: 'draft', draft })
    expect(reviewed['alsoIn']).toHaveLength(2)
    const publish = { id: model, draft, review: reviewed['review'], baseRevision: numberIn(await boss.do('fetch', { id: model })), changeId: boss.changeId() }
    const merged = good(await boss.send('merge', publish))
    expect(merged).toMatchObject({ status: 'merged' })
    expect(good(await boss.send('merge', publish))['change']).toBe(idIn(merged, 'change'))
    expect(await cellsIn(mia, model, 'Sheet1!J5')).toEqual([[total]])
    expect(await textsOf(mia, deck)).toContain('Sales ' + total)
    expect(await textsOf(mia, memo)).toContain('Quarterly sales ' + total)
    const workbook = await given(boss, model), slides = await given(boss, deck), report = await given(boss, memo)
    const exported = OfficePackage.open(workbook)
    expect(exported.paths).toContain('xl/pivotTables/pivotTable1.xml')
    expect(exported.paths.some((path) => path.startsWith('xl/charts/chart'))).toBe(true)
    const reopened = async (kind: 'xlsx' | 'pptx' | 'docx', bytes: Uint8Array) => idIn(good(await sendBack(boss, kind, bytes)))
    expect(await cellsIn(boss, await reopened('xlsx', workbook), 'Sheet1!J5')).toEqual([[total]])
    expect(await textsOf(boss, await reopened('pptx', slides))).toContain('Sales ' + total)
    expect(await textsOf(boss, await reopened('docx', report))).toContain('Quarterly sales ' + total)
    await boss.do('undo', { of: [idIn(merged, 'change')] })
    expect(await cellsIn(mia, model, 'Sheet1!C2')).toEqual([[18]])
    expect(await cellsIn(mia, model, 'Sheet1!J5')).toEqual([[null]])
    expect(await textsOf(mia, deck)).toContain('Sales TOTAL')
    expect(await textsOf(mia, memo)).toContain('Quarterly sales TOTAL')
  } finally { await files.close() }
}, 90_000)
