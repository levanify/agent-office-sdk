import type { Fields, Step, Task } from './finance-tasks.ts'

const cells = (at: string, values: readonly (readonly unknown[])[]): Fields => ({ edit: 'setCells', at, values })
const model = (title: string, values: readonly (readonly unknown[])[], more: readonly Fields[] = []): Step => ({ makes: 'book', type: 'spreadsheet', title, edits: [{ edit: 'renameSheet', sheet: 'Sheet1', name: 'Model' }, cells('Model!A1', values), ...more] })
const edits = (...all: readonly Fields[]): Step => ({ of: 'book', edits: all })
const reads: Step = { act: 'fetch', with: { id: '{book}', what: 'content' } }
const years = [['SEK million', '2025', '2026'], ['Growth', 0.05, 0.08], ['Revenue', 200, '=B3*(1+C2)'], ['Costs', 150, 160], ['Profit', '=B3-B4', '=C3-C4']]

export const tasksInModels: readonly Task[] = [
  {
    name: 'add a year', asked: 'Add 2027 to the Norrfjord Shipping model, with 10% growth and costs of 170. The profit should calculate itself.',
    given: [model('Norrfjord Shipping model', years)],
    does: [reads, edits(cells('Model!D1', [['2027'], [0.1], ['=C3*(1+D2)'], [170], ['=D3-D4']]))],
    holds: [{ of: 'book', says: ['Costs | 150 | 160 | 170', 'Profit | 50 | 56 | 67.6'] }, { of: 'book', after: [cells('Model!B3', [[300]])] }, { of: 'book', says: ['Profit | 150 | 164 | 186.4'] }],
  },
  {
    name: 'correct an input', asked: 'Net debt in the Lindqvist Foods valuation is wrong. It is 158 and not 142, says their report for the first quarter at https://example.com/lindqvist-q1. Put it right and say where it is from.',
    given: [model('Lindqvist Foods valuation', [['SEK million', '2026'], ['Enterprise value', 548], ['Net debt', 142], ['Equity value', '=B2-B3']])],
    does: [reads, edits(cells('Model!B3', [[158]]), { edit: 'citeSource', at: 'Model!B3', web: 'https://example.com/lindqvist-q1', quote: '158' })],
    holds: [{ of: 'book', says: ['Net debt | 158', 'Equity value | 390'], neverSays: ['142'] }, { sourced: 'book', at: ['Model!B3'] }],
  },
  {
    name: 'find the price', asked: 'At what price per tonne does Kestrel Paper make a profit of exactly 40? Put that price into the model.',
    given: [model('Kestrel Paper unit economics', [['Price per tonne', 100], ['Tonnes', 2], ['Costs', 170], ['Profit', '=B1*B2-B3']])],
    does: [reads, edits({ edit: 'goalSeek', result: 'Model!B4', wanted: 40, input: 'Model!B1' })],
    holds: [{ of: 'book', says: ['Price per tonne | 105', 'Profit | 40'] }, { of: 'book', after: [cells('Model!B3', [[160]])] }, { of: 'book', says: ['Profit | 50'] }],
  },
  {
    name: 'show the sensitivity', asked: 'In the Saltmarsh Energy model, show from A6 on what the value per share is with a multiple of 8, 9 and 10, and with net debt of 100 and 120.',
    given: [model('Saltmarsh Energy value', [['EBITDA', 50], ['Multiple', 9], ['Net debt', 100], ['Value per share', '=(B1*B2-B3)/10']])],
    does: [reads, edits(cells('Model!A6', [['=B4', 8, 9, 10], [100], [120]]), { edit: 'setSensitivityTable', range: 'Model!A6:D8', rowInput: 'Model!B2', columnInput: 'Model!B3' })],
    holds: [{ of: 'book', says: ['100 | 30 | 35 | 40', '120 | 28 | 33 | 38'] }, { of: 'book', after: [cells('Model!B1', [[60]])] }, { of: 'book', says: ['100 | 38 | 44 | 50'] }],
  },
  {
    name: 'add a segment', asked: 'Harbour Lane Retail has a new segment, Services, with 30 in 2025 and 45 in 2026. Put it under Stores in the revenue table, and keep the total right.',
    given: [model('Harbour Lane Retail segments', [['Segment', '2025', '2026'], ['Stores', 100, 110], ['Online', 60, 90], ['Total', '=SUM(B2:B3)', '=SUM(C2:C3)']])],
    does: [reads, edits({ edit: 'insertRows', before: 'Model!3', values: [['Services', 30, 45]] })],
    holds: [{ of: 'book', says: ['Stores | 100 | 110\nServices | 30 | 45\nOnline', 'Total | 190 | 245'] }, { of: 'book', after: [cells('Model!C3', [[55]])] }, { of: 'book', says: ['Total | 190 | 255'] }],
  },
  {
    name: 'put the deals in order', asked: 'Sort the deals of Pinecroft Capital with the largest price first, and make it a table called Deals.',
    given: [model('Pinecroft Capital deals', [['Company', 'Price'], ['Osprey Mills', 45], ['Tern Logistics', 120], ['Wren Foods', 80]])],
    does: [reads, edits({ edit: 'setTable', range: 'Model!A1:B4', name: 'Deals' }, { edit: 'sort', range: 'Deals', by: [{ column: 'Price', descending: true }] })],
    holds: [{ of: 'book', says: ['Tern Logistics | 120\nWren Foods | 80\nOsprey Mills | 45'] }, { saved: 'book', part: 'tables/', has: ['displayName="Deals"'] }],
  },
  {
    name: 'mark what breaks a covenant', asked: 'Colour the leverage of Dunlin Steel red wherever it is above the covenant of 3.5 times.',
    given: [model('Dunlin Steel covenants', [['Quarter', 'Leverage'], ['Q1', 3.1], ['Q2', 3.7], ['Q3', 3.4]])],
    does: [reads, edits({ edit: 'setConditionalFormats', range: 'Model!B2:B4', rules: [{ when: 'value', is: 'greaterThan', value: 3.5, look: { fill: '#FFC7CE', colour: '#9C0006' } }] })],
    holds: [{ of: 'book', says: ['Q2 | 3.7'] }, { saved: 'book', part: 'worksheets/', has: ['operator="greaterThan"', '<formula>3.5</formula>'] }],
  },
  {
    name: 'make numbers readable', asked: 'Show the revenue of Marlowe Textiles with commas and no decimals, and the margin as a percentage with one decimal.',
    given: [model('Marlowe Textiles summary', [['Revenue', 1234567.4], ['Margin', 0.2134]])],
    does: [reads, edits({ edit: 'setStyle', range: 'Model!B1', numberFormat: '#,##0' }, { edit: 'setStyle', range: 'Model!B2', numberFormat: '0.0%' })],
    holds: [{ of: 'book', says: ['Revenue | 1,234,567', 'Margin | 21.3%'] }],
  },
  {
    name: 'draw the revenue', asked: 'Put a column chart of the revenue of Alder Creek Dairy beside the table. The title says that revenue grew every year.',
    given: [model('Alder Creek Dairy revenue', [['Year', 'Revenue'], ['2023', 41], ['2024', 47], ['2025', 52]])],
    does: [reads, edits({ edit: 'addChart', on: 'Model!D2', kind: 'column', title: 'Revenue grew every year', data: { range: 'Model!A1:B4' } })],
    holds: [{ saved: 'book', part: 'charts/', has: ['barChart', 'Revenue grew every year', 'Model!$B$2:$B$4'] }],
  },
  {
    name: 'add a bad case', asked: 'Make a copy of the sheet Model of Fenwick Marine, call it Downside, and let revenue be 20% lower there. Leave the sheet Model as it is.',
    given: [model('Fenwick Marine cases', [['Revenue', 100], ['Costs', 70], ['Profit', '=B1-B2']])],
    does: [reads, edits({ edit: 'copySheet', sheet: 'Model', name: 'Downside' }), edits(cells('Downside!B1', [[80]]))],
    holds: [{ of: 'book', at: 'Model', says: ['Revenue | 100', 'Profit | 30'] }, { of: 'book', at: 'Downside', says: ['Revenue | 80', 'Profit | 10'] }],
  },
  {
    name: 'make it ready to print', asked: 'Make the sheet Model of Heronsgate Trust ready to print: landscape, one page wide, "Confidential" at the bottom, and the heading row stays in view.',
    given: [model('Heronsgate Trust budget', [['Item', 'Budget'], ['Rent', 12], ['Staff', 48]])],
    does: [reads, edits({ edit: 'setPageSetup', sheet: 'Model', direction: 'landscape', fitWide: 1, fitTall: 0, footer: { left: 'Confidential' } }, { edit: 'setSheetView', sheet: 'Model', frozenRows: 1 })],
    holds: [{ saved: 'book', part: 'worksheets/', has: ['orientation="landscape"', 'fitToWidth="1"', 'Confidential', 'ySplit="1"'] }],
  },
  {
    name: 'answer a remark in a model', asked: 'Mia asks something in the Quillon Motors model. Answer that the new region is in since March, and close her remark.',
    given: [model('Quillon Motors model', [['Revenue', 310]]), { by: 'mia', of: 'book', edits: [{ edit: 'addComment', at: 'Model!B1', text: 'Is the new region in here?' }] }],
    does: [{ act: 'fetch', with: { id: '{book}', what: 'comments' }, as: 'remarks' }, edits({ edit: 'replyToComment', comment: '{remarks.comments.0.id}', text: 'Yes, the new region is in since March' }, { edit: 'resolveComment', comment: '{remarks.comments.0.id}' })],
    holds: [{ remarks: 'book', open: [], done: ['Is the new region in here?', 'since March'] }, { of: 'book', says: ['Revenue | 310'] }],
  },
  {
    name: 'take back a change', asked: 'Somebody overwrote the growth of Osterby Wind today with 80%. Put it back to what it was, and leave the rest as it is.',
    given: [model('Osterby Wind forecast', [['Growth', 0.08], ['Costs', 20]]), { by: 'mia', of: 'book', edits: [cells('Model!B1', [[0.8]])] }, { by: 'mia', of: 'book', edits: [cells('Model!B2', [[25]])] }],
    does: [{ act: 'fetch', with: { id: '{book}', what: 'history' }, as: 'history' }, { act: 'undo', with: { of: ['{history.changes.1.id}'] } }],
    holds: [{ of: 'book', says: ['Growth | 0.08', 'Costs | 25'] }],
  },
  {
    name: 'go back to the first version', asked: 'The Tamarind Hotels budget was better before all the changes of this week. Bring the first full version back.',
    given: [{ makes: 'book', type: 'spreadsheet', title: 'Tamarind Hotels budget' }, { of: 'book', edits: [cells('Sheet1!A1', [['Rooms', 90], ['Food', 35]])] }, { by: 'mia', of: 'book', edits: [cells('Sheet1!B1', [[70]])] }, { by: 'mia', of: 'book', edits: [cells('Sheet1!A2', [['Catering', 10]])] }],
    does: [{ act: 'fetch', with: { id: '{book}', what: 'history' }, as: 'history' }, { act: 'fetch', with: { id: '{book}', what: 'content', revision: 1 } }, { act: 'restore', with: { id: '{book}', revision: 1 } }],
    holds: [{ of: 'book', says: ['Rooms | 90', 'Food | 35'], neverSays: ['Catering'] }],
  },
  {
    name: 'build a small model', asked: 'Make a spreadsheet "Larkspur Media case": revenue of 80 in 2026, 10% growth a year until 2028, and a margin of 25%. I want to see revenue and EBITDA for the three years, and to be able to change the growth and the margin.',
    given: [],
    does: [{ makes: 'case', type: 'spreadsheet', title: 'Larkspur Media case' }, { act: 'fetch', with: { id: '{case}', what: 'edits' } }, { of: 'case', edits: [cells('Sheet1!A1', [['Growth', 0.1], ['Margin', 0.25], [null], ['Year', '2026', '2027', '2028'], ['Revenue', 80, '=B5*(1+$B$1)', '=C5*(1+$B$1)'], ['EBITDA', '=B5*$B$2', '=C5*$B$2', '=D5*$B$2']]), { edit: 'setStyle', range: 'Sheet1!B5:D6', numberFormat: '0.0' }] }],
    finds: { case: ['spreadsheet', 'Larkspur Media case'] },
    holds: [{ of: 'case', says: ['80', '88', '96.8', '20', '22', '24.2'] }],
  },
]
