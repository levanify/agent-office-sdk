const years = ['2024', '2025', '2026', '2027', '2028'], columns = ['C', 'D', 'E', 'F', 'G']
const over = (make) => columns.map((column, i) => make(column, columns[i - 1], i))

const percent = (share) => `${Number((share * 100).toFixed(2))}%`
const linkTo = (model, cell) => ({ linked: { artifact: model, address: `Model!${cell}`, format: '#,##0.0;(#,##0.0)' } })
export const halden = { name: 'Halden Foods', project: 'Project Halden', revenue: 412.5, growth: 0.068, gross: 0.385, costs: 0.226, depreciation: 0.041, tax: 0.25, discount: 0.085, after: 0.02, debt: 96.4, risk: 'Prices of raw materials rose twice in the last five years. A fall of one point in the gross margin takes about a tenth off the value of the shares.' }

// What an agent does to three empty files of an invented company, one list of edits after the other.
export const modelEdits = (its) => [[
    { edit: 'renameSheet', sheet: 'Sheet1', name: 'Assumptions' }, { edit: 'addSheet', name: 'Model' },
    { edit: 'setCells', at: 'Assumptions!A1', values: [[its.name], ['Assumptions, in millions of euros unless stated'], [null], ['Input', 'Value', 'Source'], ['Revenue 2024', its.revenue, 'Annual report 2024, page 48'], ['Growth a year', its.growth, 'Average of the last three years'], ['Gross margin', its.gross, 'Annual report 2024, page 52'], ['Operating costs, share of revenue', its.costs, 'Management'], ['Depreciation, share of revenue', its.depreciation, 'Annual report 2024, page 60'], ['Tax rate', its.tax, 'Statutory rate'], ['Discount rate', its.discount, 'Own estimate'], ['Growth after 2028', its.after, 'Own estimate'], ['Net debt', its.debt, 'Annual report 2024, page 70']] },
    { edit: 'setCells', at: 'Model!A1', values: [
      [`${its.name}, five-year plan`], ['In millions of euros'], ['', '', ...years.map(Number)],
      ['Revenue', '', ...over((c, before, i) => (i === 0 ? '=Assumptions!$B$5' : `=${before}4*(1+Assumptions!$B$6)`))],
      ['Gross profit', '', ...over((c) => `=${c}4*Assumptions!$B$7`)], ['Operating costs', '', ...over((c) => `=-${c}4*Assumptions!$B$8`)], ['EBITDA', '', ...over((c) => `=${c}5+${c}6`)],
      ['Depreciation', '', ...over((c) => `=-${c}4*Assumptions!$B$9`)], ['EBIT', '', ...over((c) => `=${c}7+${c}8`)], ['Tax', '', ...over((c) => `=-${c}9*Assumptions!$B$10`)], ['Profit after tax', '', ...over((c) => `=${c}9+${c}10`)], [null],
      ['EBITDA margin', '', ...over((c) => `=${c}7/${c}4`)], ['Growth', '', null, ...over((c, before) => `=${c}4/${before}4-1`).slice(1)], [null],
      ['Value of the company', '', '=NPV(Assumptions!B11,D11:G11)+G11*(1+Assumptions!B12)/(Assumptions!B11-Assumptions!B12)/(1+Assumptions!B11)^4'], ['Net debt', '', '=-Assumptions!B13'], ['Value of the shares', '', '=C16+C17'],
    ] },
    { edit: 'setStyle', range: 'Assumptions!A1', font: { bold: true, size: 16 } }, { edit: 'setStyle', range: 'Model!A1', font: { bold: true, size: 16 } }, { edit: 'setStyle', range: 'Assumptions!A4:C4', font: { bold: true }, borders: { bottom: 'thin' } },
    { edit: 'setStyle', range: 'Assumptions!B5:B13', font: { colour: '#0000FF' }, numberFormat: '0.0%' }, { edit: 'setStyle', range: 'Assumptions!B5', numberFormat: '#,##0.0' }, { edit: 'setStyle', range: 'Assumptions!B13', numberFormat: '#,##0.0' },
    { edit: 'setStyle', range: 'Model!C3:G3', font: { bold: true }, numberFormat: '0', borders: { bottom: 'thin' } }, { edit: 'setStyle', range: 'Model!C4:G11', numberFormat: '#,##0.0;(#,##0.0)' }, { edit: 'setStyle', range: 'Model!C13:G14', numberFormat: '0.0%' }, { edit: 'setStyle', range: 'Model!C16:C18', numberFormat: '#,##0.0;(#,##0.0)' },
    ...['A7:G7', 'A11:G11', 'A18:C18'].map((range) => ({ edit: 'setStyle', range: `Model!${range}`, font: { bold: true }, borders: { top: 'thin' } })),
    { edit: 'setSize', columns: 'Assumptions!A:A', size: 210 }, { edit: 'setSize', columns: 'Assumptions!C:C', size: 220 }, { edit: 'setSize', columns: 'Model!A:A', size: 150 }, { edit: 'setSheetView', sheet: 'Model', frozenRows: 3, gridLines: false },
  ],
  [
    { edit: 'addChart', on: 'Model!I5', kind: 'column', title: 'Revenue and EBITDA', data: { series: [{ name: '=Model!A4', values: 'Model!C4:G4' }, { name: '=Model!A7', values: 'Model!C7:G7' }], labels: 'Model!C3:G3' } },
  ]]
export const deckEdits = (its, model) => [[
    { edit: 'addSlide', layout: 'Title Slide', title: its.name },
    { edit: 'addSlide', layout: 'Title Only', title: `Revenue ${its.growth < 0 ? 'falls to' : 'passes'} ${(Math.floor(its.revenue * (1 + its.growth) ** 4 / 10) * 10).toLocaleString('en')} million euros in 2028` }, { edit: 'addSlide', layout: 'Title Only', title: 'What the company is worth' },
  ],
  [
    { edit: 'addChart', on: 'Slide 2', kind: 'column', title: 'In millions of euros', position: { x: 60, y: 130, width: 840, height: 350 }, data: { artifact: model, labels: 'Model!C3:G3', series: [{ name: '=Model!A4', values: 'Model!C4:G4' }, { name: '=Model!A7', values: 'Model!C7:G7' }] } },
    { edit: 'addTable', slide: 'Slide 3', position: { x: 60, y: 140, width: 560 }, name: 'Value', content: [['In millions of euros', 'Today'], ...[['Value of the company', 'C16'], ['Net debt', 'C17'], ['Value of the shares', 'C18']].map(([name, cell]) => [name, linkTo(model, cell)])], headingRow: true, bandedRows: true, totalRow: true },
  ]]
export const reportEdits = (its, model) => [[{ edit: 'insertBlocks', where: 'end', blocks: [
    { paragraph: its.name, named: 'Title' }, { paragraph: 'Summary', named: 'Heading 1' },
    { paragraph: 'We expect revenue of REVENUE million euros in 2028. The EBITDA margin stays at MARGIN. On these numbers the shares are worth SHARES million euros.' },
    { paragraph: 'How we got there', named: 'Heading 1' }, { paragraph: `Revenue grows at the average rate of the last three years. Margins do not change. We discount at ${percent(its.discount)} and let the business grow by ${percent(its.after)} a year after 2028.` },
    { table: { content: [['In millions of euros', '2024', '2028'], ...[['Revenue', 4], ['EBITDA', 7], ['Profit after tax', 11]].map(([name, line]) => [name, linkTo(model, `C${line}`), linkTo(model, `G${line}`)])], headingRows: 1 } },
    { paragraph: 'Risks', named: 'Heading 1' }, { paragraph: its.risk },
  ] }],
  [['REVENUE', 'G4', '#,##0'], ['MARGIN', 'G13', '0.0%'], ['SHARES', 'C18', '#,##0']].map(([find, cell, format]) => ({ edit: 'linkTo', at: 'paragraph 3', part: { find }, artifact: model, address: `Model!${cell}`, format }))]

/** The model of an invented company, in a folder of its own. `act` carries one action to the server. */
export async function makeExampleModel(act) {
  let turn = 0
  const good = async (name, input) => { let reply = await act(name, input); for (let tries = 0; reply.error?.refused === 'again' && tries < 10; tries++) reply = await act(name, input); if (reply.seen === undefined) throw new Error(`${name} was refused: ${JSON.stringify(reply)}`); return reply }
  const change = (name, input) => good(name, { changeId: `g1-example-${turn++}`, ...input })
  const edit = async (id, edits) => { const seen = await good('fetch', { id, what: 'outline' }); return change('edit', { id, baseRevision: seen.revision, request: seen.request, seen: [seen.seen], edits }) }

  const folder = (await change('create', { type: 'folder', title: 'Project Halden' })).id
  const model = (await change('create', { type: 'spreadsheet', title: 'Halden Foods model', in: folder })).id
  for (const edits of modelEdits(halden)) await edit(model, edits)
  return { folder, model, change, edit, good }
}

/** The same company, made the way an agent makes it: the model, and a deck and a report that show its numbers. */
export async function makeExampleFiles(act) {
  const { folder, model, change, edit, good } = await makeExampleModel(act)
  const deck = (await change('create', { type: 'deck', title: 'Halden Foods for the board', in: folder })).id
  for (const edits of deckEdits(halden, model)) await edit(deck, edits)
  const report = (await change('create', { type: 'document', title: 'Halden Foods report', in: folder })).id
  for (const edits of reportEdits(halden, model)) await edit(report, edits)
  return { folder, model, deck, report, edit, good }
}
