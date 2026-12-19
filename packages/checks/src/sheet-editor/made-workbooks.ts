import { OpenArtifact, type Context, type RawEdit } from '@office/core'
import { saveSnapshot, sheet } from '@office/sheet'
import { writtenWorkbook } from '../../../sheet/src/calculator/written-workbook.ts'

type Value = string | number | boolean | null
const now = '2026-12-19T00:00:00Z'
function made(batches: readonly (readonly RawEdit[])[]): Uint8Array {
  let count = 0
  const file = new OpenArtifact(sheet, sheet.empty('Plan')), context: Context = { ids: { next: () => `k${(++count).toString(36)}` }, author: 'u_me', authorName: 'Ada', now, linked: () => undefined, upload: () => undefined }
  for (const edits of batches) { const done = file.request(edits, context, { now, fresh: 'no' }); if ('refusal' in done) throw new Error(done.refusal.message) }
  return file.save()
}
const money = '#,##0.0_);(#,##0.0);"-"_)', letters = ['C', 'D', 'E', 'F', 'G', 'H'] as const, later = [['C', 'D'], ['D', 'E'], ['E', 'F'], ['F', 'G'], ['G', 'H']] as const, planned = later.slice(1)
const style = (range: string, more: Readonly<Record<string, unknown>>): RawEdit => ({ edit: 'setStyle', range: `Model!${range}`, ...more })
const grey = { italic: true, colour: '#6b7280' } as const, heading = { font: { bold: true, colour: '#FFFFFF' }, fill: '#1F3A5F' } as const, input = { font: { colour: '#1F5EFF' } } as const
export function smallModel(): Uint8Array {
  const rows: readonly (readonly Value[])[] = [
    ['Orchard Juice Co'], ['Operating model, USD thousands'], [null], ['', null, '2024A', '2025A', '2026E', '2027E', '2028E', '2029E'],
    ['Bottles sold (thousands)', null, 410, 455, ...planned.map(([a, b]) => `=${a}5*(1+${b}18)`)], ['Price per bottle', null, 2.4, 2.5, ...planned.map(([a, b]) => `=${a}6*(1+${b}19)`)],
    ['Revenue', null, ...letters.map((c) => `=${c}5*${c}6`)], ['Growth', null, null, ...later.map(([a, b]) => `=${b}7/${a}7-1`)], [null],
    ['Fruit and glass', null, ...letters.map((c) => `=-${c}7*${c}20`)], ['Staff', null, -210, -222, ...planned.map(([a]) => `=${a}11*1.04`)], ['Other costs', null, ...letters.map((c) => `=-${c}7*0.12`)],
    ['Operating profit', null, ...letters.map((c) => `=SUM(${c}7,${c}10:${c}12)`)], ['Margin', null, ...letters.map((c) => `=${c}13/${c}7`)], [null], [null],
    ['Assumptions'], ['Volume growth', null, null, null, 0.08, 0.07, 0.06, 0.05], ['Price growth', null, null, null, 0.03, 0.025, 0.025, 0.02], ['Fruit and glass, % of revenue', null, 0.46, 0.45, 0.445, 0.44, 0.435, 0.43],
  ]
  const deals: readonly (readonly Value[])[] = [['Buyer', 'Region', 'Value'], ['Alder', 'North', 120], ['Birch', 'South', 80], ['Cedar', 'North', 45], ['Elm', 'West', 210], ['Fir', 'South', 15]]
  return made([
    [{ edit: 'renameSheet', sheet: 'Sheet1', name: 'Model' }], [{ edit: 'setCells', at: 'Model!A1', values: rows.map((row) => Array.from({ length: 8 }, (_, i) => row[i] ?? null)) }],
    [style('A1', { font: { bold: true, size: 14 } }), style('A2', { font: grey }), style('A4:H4', { ...heading, alignment: { across: 'right' } }), style('A17:H17', heading), style('C5:H5', { numberFormat: money }), style('C6:H6', { numberFormat: '0.00' }), style('C7:H7', { numberFormat: money }), style('C10:H13', { numberFormat: money }), style('C8:H8', { numberFormat: '0.0%', font: grey }), style('C14:H14', { numberFormat: '0.0%', font: grey }),
      style('A7:H7', { font: { bold: true }, borders: { top: 'thin' } }), style('A13:H13', { font: { bold: true }, borders: { top: 'thin', bottom: 'double' } }), style('C18:H20', { numberFormat: '0.0%', ...input }), style('C5:D6', input), style('C11:D11', input)],
    [{ edit: 'setSize', columns: 'Model!A:A', size: 178 }, { edit: 'setSize', columns: 'Model!B:B', size: 14 }, { edit: 'setSize', columns: 'Model!C:H', size: 62 }, { edit: 'setGroup', rows: 'Model!10:12', level: 1 }, { edit: 'setSheetView', sheet: 'Model', frozenRows: 4, frozenColumns: 2 }, { edit: 'setNote', cell: 'Model!C11', text: 'From the payroll file' }],
    [{ edit: 'addSheet', name: 'Deals' }, { edit: 'addSheet', name: 'Notes' }],
    [{ edit: 'setCells', at: 'Deals!A1', values: deals }, { edit: 'setCells', at: 'Notes!A1', values: [['Wrapped text goes over several lines when the column is narrow', 1], ['Merged heading', null], [0.125, 46000]] }, { edit: 'setStyle', range: 'Notes!A1', alignment: { wrap: true } }, { edit: 'mergeCells', range: 'Notes!A2:C2', how: 'merge' }, { edit: 'setStyle', range: 'Notes!A2:C2', alignment: { across: 'centre' }, fill: { theme: 'accent1' } }, { edit: 'setStyle', range: 'Notes!B3', numberFormat: 'd mmm yyyy' }],
  ])
}
export function addInSheet(): Uint8Array {
  return saveSnapshot(writtenWorkbook({ sheets: { Plan: { A1: 1, A2: 2, A3: 3, B1: { formula: '=_xll.PRICE(A1)', saved: 5 }, B2: { formula: '=_xll.PRICE(A2)', saved: 8 }, B3: { formula: '=_xll.PRICE(A3)' }, C1: { formula: '=B1*2', saved: 11 } } } }))
}
const letterOf = (column: number): string => String.fromCharCode(64 + column)
export function largeSheet(rows: number, columns: number, more: readonly (readonly RawEdit[])[] = []): Uint8Array {
  const last = letterOf(columns), values = Array.from({ length: rows }, (_, r) => Array.from({ length: columns }, (_, c): Value => (c === 0 ? `Line ${r + 1}` : c === columns - 1 ? `=SUM(B${r + 1}:${letterOf(columns - 1)}${r + 1})` : ((r * 7919 + c * 104729) % 100000) / 10 - 2000)))
  const on = (range: string, more: Readonly<Record<string, unknown>>): RawEdit => ({ edit: 'setStyle', range: `Sheet1!${range}`, ...more }), blocks = Array.from({ length: Math.ceil(rows / 5_000) }, (_, i) => i * 5_000)
  return made([...blocks.map((r): readonly RawEdit[] => [{ edit: 'setCells', at: `Sheet1!A${r + 1}`, values: values.slice(r, r + 5_000) }]),
    [on(`B1:${last}${rows}`, { numberFormat: money }), on(`C1:C${rows}`, { fill: '#EAF1FB' }), on(`E1:E${rows}`, { numberFormat: '0.00', font: { italic: true } }), on(`${last}1:${last}${rows}`, { font: { bold: true }, borders: { left: 'thin' } }), { edit: 'setSheetView', sheet: 'Sheet1', frozenRows: 1, frozenColumns: 1 }], ...more])
}
export function busySheet(rows: number): Uint8Array {
  const kinds = ['column', 'line', 'stacked_column', 'bar'] as const, charts = Array.from({ length: 12 }, (_, i): RawEdit => ({ edit: 'addChart', on: `Sheet1!L${i * 180 + 3}`, kind: kinds[i % 4] ?? 'column', title: `Lines ${i * 180 + 1} to ${i * 180 + 12}`, data: { series: [{ name: 'B', values: `Sheet1!B${i * 180 + 1}:B${i * 180 + 12}` }, { name: 'D', values: `Sheet1!D${i * 180 + 1}:D${i * 180 + 12}` }], labels: `Sheet1!A${i * 180 + 1}:A${i * 180 + 12}` } }))
  const rules: readonly RawEdit[] = [{ edit: 'setConditionalFormats', range: `Sheet1!D1:D${rows}`, rules: [{ when: 'colourScale', stops: [{ at: 'min', colour: '#F8696B' }, { at: { at: 'percentile', value: 50 }, colour: '#FFEB84' }, { at: 'max', colour: '#63BE7B' }] }] }, { edit: 'setConditionalFormats', range: `Sheet1!F1:F${rows}`, rules: [{ when: 'bar', colour: '#638EC6' }] }, { edit: 'setConditionalFormats', range: `Sheet1!G1:G${rows}`, rules: [{ when: 'value', is: 'lessThan', value: 0, look: { fill: '#FFC7CE', colour: '#9C0006' } }] }]
  return largeSheet(rows, 10, [rules, charts])
}
