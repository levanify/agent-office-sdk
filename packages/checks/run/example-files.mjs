const years = ['2024', '2025', '2026', '2027', '2028'], columns = ['C', 'D', 'E', 'F', 'G']
const over = (make) => columns.map((column, i) => make(column, columns[i - 1], i))

/** An invented company, made the way an agent makes it: a model, a deck and a report that show its numbers. `act` carries one action to the server. */
export async function makeExampleFiles(act) {
  let turn = 0
  const good = async (name, input) => { const reply = await act(name, input); if (reply.seen === undefined) throw new Error(`${name} was refused: ${JSON.stringify(reply)}`); return reply }
  const change = (name, input) => good(name, { changeId: `g1-example-${turn++}`, ...input })
  const edit = async (id, edits) => { const seen = await good('fetch', { id, what: 'outline' }); return change('edit', { id, baseRevision: seen.revision, request: seen.request, seen: [seen.seen], edits }) }

  const folder = (await change('create', { type: 'folder', title: 'Project Halden' })).id
  const model = (await change('create', { type: 'spreadsheet', title: 'Halden Foods model', in: folder })).id
  await edit(model, [
    { edit: 'renameSheet', sheet: 'Sheet1', name: 'Assumptions' }, { edit: 'addSheet', name: 'Model' },
    { edit: 'setCells', at: 'Assumptions!A1', values: [['Halden Foods'], ['Assumptions, in millions of euros unless stated'], [null], ['Input', 'Value', 'Source'], ['Revenue 2024', 412.5, 'Annual report 2024, page 48'], ['Growth a year', 0.068, 'Average of the last three years'], ['Gross margin', 0.385, 'Annual report 2024, page 52'], ['Operating costs, share of revenue', 0.226, 'Management'], ['Depreciation, share of revenue', 0.041, 'Annual report 2024, page 60'], ['Tax rate', 0.25, 'Statutory rate'], ['Discount rate', 0.085, 'Own estimate'], ['Growth after 2028', 0.02, 'Own estimate'], ['Net debt', 96.4, 'Annual report 2024, page 70']] },
    { edit: 'setCells', at: 'Model!A1', values: [
      ['Halden Foods, five-year plan'], ['In millions of euros'], ['', '', ...years.map(Number)],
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
  ])
  await edit(model, [
    { edit: 'addChart', on: 'Model!I3', kind: 'column', title: 'Revenue and EBITDA', data: { series: [{ name: '=Model!A4', values: 'Model!C4:G4' }, { name: '=Model!A7', values: 'Model!C7:G7' }], labels: 'Model!C3:G3' } },
  ])

  const deck = (await change('create', { type: 'deck', title: 'Halden Foods for the board', in: folder })).id
  await edit(deck, [
    { edit: 'setText', at: 'Slide 1/Title 1', text: 'Halden Foods' },
    { edit: 'addSlide', layout: 'Title Only', title: 'Revenue passes 530 million euros in 2028' }, { edit: 'addSlide', layout: 'Title Only', title: 'What the company is worth' },
  ])
  await edit(deck, [
    { edit: 'addChart', on: 'Slide 2', kind: 'column', title: 'Revenue and EBITDA, in millions of euros', position: { x: 60, y: 130, width: 560, height: 340 }, data: { artifact: model, range: 'Model!C3:G7', labels: 'Model!C3:G3', series: [{ name: 'Revenue', values: 'Model!C4:G4' }, { name: 'EBITDA', values: 'Model!C7:G7' }] } },
    { edit: 'addTable', slide: 'Slide 3', position: { x: 60, y: 140, width: 560 }, content: [['In millions of euros', 'Today'], ['Value of the company', ''], ['Net debt', ''], ['Value of the shares', '']], headingRow: true, bandedRows: true, totalRow: true },
  ]).catch(async (error) => { process.stdout.write(`${error.message}\n`) })

  const report = (await change('create', { type: 'document', title: 'Halden Foods report', in: folder })).id
  await edit(report, [{ edit: 'insertBlocks', where: 'end', blocks: [
    { paragraph: 'Halden Foods', named: 'Title' }, { paragraph: 'Summary', named: 'Heading 1' },
    { paragraph: 'We expect revenue of REVENUE million euros in 2028. The EBITDA margin stays at MARGIN. On these numbers the shares are worth SHARES million euros.' },
    { paragraph: 'How we got there', named: 'Heading 1' }, { paragraph: 'Revenue grows at the average rate of the last three years. Margins do not change. We discount at 8.5% and let the business grow by 2% a year after 2028.' },
    { table: { rows: [['In millions of euros', '2024', '2028'], ['Revenue', '', ''], ['EBITDA', '', ''], ['Profit after tax', '', '']], headerRows: 1, totalRow: false } },
    { paragraph: 'Risks', named: 'Heading 1' }, { paragraph: 'Prices of raw materials rose twice in the last five years. A fall of one point in the gross margin takes about a tenth off the value of the shares.' },
  ] }])
  return { folder, model, deck, report, edit, good }
}
