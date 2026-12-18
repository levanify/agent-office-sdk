import { placeFrom } from './packages/core/src/public.ts'
import { markOf } from './packages/sheet/src/read/marks.ts'
import { placeAt } from './packages/sheet/src/read/places.ts'
import { atNine, calculated, contextOf, openSheet } from './packages/sheet/src/changing/on-the-rich-workbook.ts'
const shapes: any = {
  numbers: (row: number) => Array.from({ length: 20 }, (_, i) => row * i),
  unit: (row: number) => ['USD m', row, `${row}%`], texts: (row: number) => [`Remark ${row} about 5%`],
  total: (row: number) => [...Array.from({ length: 15 }, () => null), row, `=SUM($P$1:$P$${row + 1})`, `=COUNT($P$1:$P$${row + 1})`],
  turns: (row: number) => (row % 2 === 0 ? ['Year', 'USD m'] : [1.5, 2.5]),
}
const cpu = () => process.cpuUsage().user / 1000
for (const [name, line] of Object.entries<any>(shapes)) {
  const file = openSheet(calculated()), rows = 20_000; let t = cpu()
  file.request([{ edit: 'addSheet', name: 'Many' }], contextOf(), atNine)
  file.request([{ edit: 'setCells', at: 'Many!A1', values: Array.from({ length: rows }, (_, row) => line(row)) }], contextOf(), atNine)
  const wrote = cpu() - t; t = cpu(); file.settle(atNine); const settled = cpu() - t; t = cpu()
  markOf(file.reader, placeFrom(placeAt(file.reader, `Many!A1:T${rows}`) ?? ''))
  console.log(name, 'write', Math.round(wrote), 'settle', Math.round(settled), 'mark', Math.round(cpu() - t))
}
