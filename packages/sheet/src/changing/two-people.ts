interface Said { readonly edit: string; readonly [field: string]: unknown }
export interface Situation { readonly says: string; readonly one: readonly Said[]; readonly other: readonly Said[]; readonly asks: boolean }
type Cell = string | number | null
const type = (at: string, ...values: readonly Cell[]): Said => ({ edit: 'setCells', at: `Plan!${at}`, values: [values] })
const insert = (row: number, ...values: readonly Cell[]): Said => ({ edit: 'insertRows', before: `Plan!${row}`, ...(values.length === 0 ? { count: 1 } : { values: [values] }) })
const remove = (row: number): Said => ({ edit: 'deleteRows', rows: `Plan!${row}:${row}` })
const look = (range: string, bold = true): Said => ({ edit: 'setStyle', range: `Plan!${range}`, font: { bold } })
const percent = (range: string): Said => ({ edit: 'setStyle', range: `Plan!${range}`, numberFormat: '0.0%' })
const ask = (says: string, one: readonly Said[], other: readonly Said[]): Situation => ({ says, one, other, asks: true })
const fine = (says: string, one: readonly Said[], other: readonly Said[]): Situation => ({ says, one, other, asks: false })
const thousands = (): Said => type('A1', '$ in thousands'), next = (): Said => type('C2', 'FY27')

export const situations = (): readonly Situation[] => [
  ask('Both type APAC, 100, into their own blank row inside one total', [type('A5', 'APAC', null, 100)], [type('A6', 'APAC', null, 100)]),
  ask('Both insert a row with a number inside one total', [insert(5, 'APAC', null, 100)], [insert(6, 'APAC', null, 100)]),
  ask('One pastes numbers into blank cells of a total, the other types one there', [type('B5', 1, 2)], [type('C6', 3)]),
  ask('One deletes a line of a total, the other adds one', [remove(4)], [type('C5', 100)]),
  ask('One clears a number in a total, the other adds one', [type('C4', '')], [type('C5', 100)]),
  fine('Both insert an empty row in one place', [insert(5)], [insert(5)]),
  fine('One adds a revenue line and the other a cost line. Both end up in profit', [type('C5', 100)], [type('C10', 40)]),
  fine('They add lines to one total, in different years', [type('B5', 100)], [type('C6', 100)]),
  ask('One adds a number to a blank row of a total, the other makes the total end above it', [type('C5', 100)], [type('C7', '=SUM(C3:C4)')]),
  ask('One adds a number to a total, the other types a number over the total', [type('C5', 100)], [type('C7', 300)]),
  ask('One adds a number to a total, the other deletes the total', [type('C5', 100)], [remove(7)]),
  ask('One adds a number to a total, the other rewrites the total and still includes that row', [type('C5', 100)], [type('C7', '=SUM(C3:C6)+0')]),
  fine('One changes a number that was in the total already, the other rewrites the total', [type('C3', 90)], [type('C7', '=SUM(C3:C6)+0')]),
  fine('One adds a number to a total, the other changes the total of another year', [type('C5', 100)], [type('B7', '=SUM(B3:B4)')]),
  fine('They change two numbers that were there already', [type('C3', 90)], [type('C4', 80)]),
  ask('They change the same number', [type('C3', 90)], [type('C3', 91)]),
  fine('One types words in a blank row of a total, the other a number', [type('A5', 'To come')], [type('C6', 100)]),
  ask('The label above the table goes from millions to thousands, the other types a number', [thousands()], [type('C5', 5)]),
  fine('That label, and a number in the table below with its own label', [thousands()], [type('C16', 12)]),
  ask('A new label inside a table, and a number far to the right of it', [type('A8', 'Cost of sales, in thousands')], [type('C9', 12)]),
  fine('Both type numbers under the same unchanged label', [type('C3', 5)], [type('C8', 6)]),
  ask('The heading FY26 becomes FY27, the other types in that column', [next()], [type('C3', 5)]),
  fine('That heading, and a number in the next column', [next()], [type('B3', 5)]),
  ask('A column becomes percentages, the other types in it', [percent('C3:C4')], [type('C3', 5)]),
  fine('A column becomes bold, the other types in it', [look('C3:C4')], [type('C3', 5)]),
  ask('Both give one cell another look', [look('C3')], [look('C3:C4', false)]),
  ask('One deletes a row, the other types in it', [remove(4)], [type('C4', 5)]),
  ask('One deletes a row, the other writes a formula that uses it', [remove(4)], [type('C13', '=C4')]),
  ask('One adds up a range, the other inserts a row in the middle of it', [type('C13', '=SUM(C3:C6)')], [insert(5, null, null, 7)]),
  ask('One adds up a range by its name, the other inserts a row in the middle of it', [type('C13', '=SUM(AllRevenue)')], [insert(5, null, null, 7)]),
  fine('One adds up a range, the other inserts a row somewhere else', [type('C13', '=SUM(C3:C6)')], [insert(9, null, null, 7)]),
  fine('Two formulas over the same range', [type('C13', '=SUM(C3:C6)')], [type('B13', '=SUM(C3:C6)')]),
  fine('Price and volume, which both lead to the same result', [type('C16', 12)], [type('C17', 3)]),
  ask('The label goes from millions to thousands, the other inserts a row with a number', [thousands()], [insert(5, 'APAC', null, 5)]),
  fine('That label, and an empty row', [thousands()], [insert(5)]),
  ask('That label, and a row with a number right under the last line of the table', [thousands()], [insert(13, null, null, 5)]),
  ask('A new label inside the table, and a number typed right under its last line', [type('A8', 'Cost of sales, in thousands')], [type('C13', 5)]),
  ask('The heading FY26 becomes FY27, the other inserts a row with a number in that column', [next()], [insert(5, null, null, 5)]),
  fine('That heading, and a row with a number only in the next column', [next()], [insert(5, null, 5)]),
  ask('A column becomes percentages, the other inserts a row with a number in it', [percent('C3:C6')], [insert(5, null, null, 5)]),
  fine('A column becomes bold, the other inserts a row with a number in it', [look('C3:C6')], [insert(5, null, null, 5)]),
  ask('The label is cleared, the other types a number', [type('A1', '')], [type('C3', 5)]),
  ask('Both write a formula into their own blank row inside one total', [type('C5', '=C16')], [type('C6', '=C17')]),
  ask('One writes a formula into a blank row of a total, the other types a number in another', [type('C5', '=C16')], [type('C6', 100)]),
  ask('Both insert a row with a formula inside one total', [insert(5, null, null, '=1+1')], [insert(6, null, null, '=1+1')]),
  fine('A formula takes the place of a number, the other adds a line to the same total', [type('C4', '=C16')], [type('C5', 100)]),
  ask('The label goes from millions to thousands, the other writes a formula over the table', [thousands()], [type('B18', '=SUM(C3:C4)')]),
  ask('The row with the unit label is deleted, the other types a number in the table below it', [remove(1)], [type('C3', 5)]),
  ask('The row with the headings is deleted, the other types a number under one of them', [remove(2)], [type('C3', 5)]),
  fine("The row of another table's label is deleted, the other types a number in the first table", [remove(14)], [type('C3', 5)]),
  ask('The label loses its unit and keeps its words, the other types a number', [type('A1', 'Revenue')], [type('C3', 5)]),
]
