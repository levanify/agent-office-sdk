import './read-tsx.mjs'
import { atNine, contextOf, openSheet, calculated } from '../../sheet/src/changing/on-the-rich-workbook.ts'
const bytes = calculated()
const look = (file, name, box) => { const s = file.reader.sheets.find((x) => x.name === name); const out = []; for (let r = box[0]; r <= box[1]; r++) for (let c = box[2]; c <= box[3]; c++) { const rk = s.rows.keyAt(r), ck = s.columns.keyAt(c), cell = rk === undefined || ck === undefined ? undefined : s.cell(rk, ck); if (cell) out.push(`${String.fromCharCode(64 + c)}${r} ${JSON.stringify({ typed: cell.typed, f: cell.formula?.text ?? cell.formula?.kind, result: cell.result, spill: cell.spilledFrom })}`) } return out.join('\n') }
const one = (label, steps, name, box) => {
  const file = openSheet(bytes), undo = []
  console.log(`== ${label}\nbefore\n${look(file, name, box)}`)
  for (const edit of steps) { const done = file.request([edit], contextOf('u_1', `s${undo.length}x`), atNine); if ('refusal' in done) console.log('refused', done.refusal.message); else undo.push(done.undo); console.log(`after ${edit.edit}\n${look(file, name, box)}`) }
  if (process.argv[3] === 'settle') { file.settle(atNine); console.log(`settled\n${look(file, name, box)}`) }
  while (undo.length) { file.accept(undo.pop(), atNine, {}, 'undo'); console.log(`undone\n${look(file, name, box)}`) }
  file.settle(atNine); console.log(`settled at the end\n${look(file, name, box)}`)
  const again = openSheet(file.save()); console.log(`saved and opened\n${look(again, name, box)}`)
}
const which = process.argv[2]
if (which === '204') one('204', [{ edit: 'setCells', at: "'Model'!E2", values: [['=SUM(AllRevenue)', '=RAND()', '=SUM(AllRevenue)'], ['=SUM(A1:C3)', '=SEQUENCE(3)', 'FY27']] }], 'Model', [1, 7, 5, 8])
if (which === '297b') one('297b', [{ table: 'Model!E2', range: 'Model!D1:E2', keepNumbers: true, edit: 'setSensitivityTable' }, { edit: 'insertCells', range: "'Model'!C2:C4", shift: 'right' }], 'Model', [1, 4, 3, 8])
if (which === '297') one('297', [{ table: 'Model!E2', range: 'Model!D1:E2', keepNumbers: true, edit: 'setSensitivityTable' }, { edit: 'insertCells', range: "'Model'!C2:C4", shift: 'right' }, { edit: 'deleteColumns', columns: "'Revenue'!A:B" }], 'Model', [1, 4, 3, 8])
