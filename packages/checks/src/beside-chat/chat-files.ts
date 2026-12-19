import { idIn, type Caller } from '../server/test-office.ts'

const years = ['2023', '2024', '2025', '2026E', '2027E', '2028E'], columns = ['C', 'D', 'E', 'F', 'G', 'H'], lastRow = 14
export async function model(who: Caller, title = 'Group budget 2027', into?: string, extra: readonly Readonly<Record<string, unknown>>[] = []): Promise<string> {
  const id = idIn(await who.do('create', { type: 'spreadsheet', title, ...(into === undefined ? {} : { in: into }) }))
  await who.edit(id, [
    { edit: 'setCells', at: 'Sheet1!B2', values: [['Group budget'], ['In millions of dollars']] },
    { edit: 'setCells', at: 'Sheet1!B5', values: [['', ...years], ['Revenue', 812, 874, 931, 1004, 1092, 1180], ['Cost of sales', ...columns.map((c, i) => (i < 3 ? [-402, -428, -447][i] ?? 0 : `=-ROUND(${c}6*0.475,0)`))], ['Gross profit', ...columns.map((c) => `=${c}6+${c}7`)], ['Staff', -188, -197, -205, -216, -231, -244], ['Other costs', -71, -74, -80, -83, -88, -92], ['Operating profit', ...columns.map((c) => `=SUM(${c}8:${c}10)`)], [], ['Gross margin', ...columns.map((c) => `=${c}8/${c}6`)], ['Operating margin', ...columns.map((c) => `=${c}11/${c}6`)]] },
    { edit: 'setStyle', range: 'Sheet1!B2', font: { bold: true, size: 16 } }, { edit: 'setStyle', range: 'Sheet1!B3', font: { colour: '#6B7280' } },
    { edit: 'setStyle', range: 'Sheet1!B5:H5', font: { bold: true, colour: '#FFFFFF' }, fill: '#14304F' }, { edit: 'setStyle', range: 'Sheet1!C5:H5', alignment: { across: 'right' } },
    { edit: 'setStyle', range: 'Sheet1!C6:H11', numberFormat: '#,##0;(#,##0)' }, { edit: 'setStyle', range: `Sheet1!C13:H${lastRow}`, numberFormat: '0.0%', font: { colour: '#4B5563' } },
    { edit: 'setStyle', range: 'Sheet1!B8:H8', font: { bold: true } }, { edit: 'setStyle', range: 'Sheet1!B11:H11', font: { bold: true }, fill: '#EAF0F7' }, { edit: 'setStyle', range: 'Sheet1!C6:H6', font: { colour: '#1F5EFF' } },
    { edit: 'setSize', columns: 'Sheet1!A:A', size: 18 }, { edit: 'setSize', columns: 'Sheet1!B:B', size: 130 }, ...extra,
  ])
  return id
}
export async function slides(who: Caller, title = 'Board meeting'): Promise<string> {
  const id = idIn(await who.do('create', { type: 'deck', title }))
  await who.edit(id, [{ edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'Revenue grew 12% in the third quarter' }, { edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'What we ask the board to decide' }])
  await who.edit(id, [{ edit: 'setText', at: 'Slide 1/Content Placeholder 2', text: 'All three regions grew, led by Asia\nThe operating margin reached 21%\nWe hired 40 engineers and closed two offices' }])
  return id
}
export async function memo(who: Caller, title = 'Memo on the third quarter'): Promise<string> {
  const id = idIn(await who.do('create', { type: 'document', title }))
  await who.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Results of the third quarter', named: 'Heading 1' }, { paragraph: 'Revenue grew 12% to 1,004 million dollars. All three regions grew, and Asia grew fastest. The operating margin rose by two points to 21%, mostly because we closed two offices.' }, { paragraph: 'Outlook', named: 'Heading 2' }, { paragraph: 'We expect the same pace for the rest of the year. The largest risk is the price of energy, which we have fixed for half of what we need.' }] }])
  return id
}
