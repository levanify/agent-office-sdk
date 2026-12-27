import { expect, it } from 'vitest'
import { atNine, contextOf, done } from './on-the-rich-workbook.ts'
import { made } from './trying-edits.ts'

it('A01 takes an error for a division by zero inside a typed formula', () => {
  const file = made({ S: { A1: 1 } })
  done(
    file.request(
      [{ edit: 'setCells', at: 'S!B1', values: [['=#DIV/0!', '=IFERROR(#DIV/0!,7)']] }],
      contextOf(),
      atNine,
    ),
  )
  const [sheet] = file.reader.sheets
  expect([...(sheet?.filledRows ?? [])].flatMap(([, row]) => [...row.values()].map((cell) => cell.result))).toEqual([
    undefined,
    { state: 'calculated', value: { error: '#DIV/0!' } },
    { state: 'calculated', value: 7 },
  ])
})
