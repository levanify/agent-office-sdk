import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

let next = 0
const author = {
  context: () => ({
    now: '2026-12-23T09:00:00.000Z',
    author: 'local',
    ids: { next: () => 'local' + ++next },
    linked: () => undefined,
    upload: () => undefined,
  }),
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const characters = [
  ['a letter with an accent', 'e\u0301'],
  ['a family', '\u{1F468}\u200D\u{1F469}\u200D\u{1F467}'],
  ['a flag', '\u{1F1F8}\u{1F1EC}'],
  ['a skin tone', '\u{1F44D}\u{1F3FD}'],
] as const

it('S07 styles whole characters and refuses a part of one [cap:SH-10] [cap:CMD-SPREADSHEET-SET-TEXT-STYLE]', () => {
  const answers = characters.map(([name, one]) => {
    const book = workbooks.create('Letters', author),
      text = `ab${one}cd`,
      [first = ''] = one,
      style = (from: number, to: number) => {
        const answer = book.edit([{ edit: 'setTextStyle', at: 'Sheet1!A1', from, to, font: { bold: true } }])
        return isRefusal(answer) ? answer.refused : 'styled'
      }
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[text]] }]))
    const inside = 2 + first.length,
      after = 2 + one.length,
      answer = [name, style(0, inside), style(inside, text.length), style(2, after)],
      [[cell] = []] = done(done(book.range('Sheet1!A1')).read()).cells
    book.dispose()
    return [...answer, (cell?.runs ?? []).map((run) => [run.text, run.font?.bold === true])]
  })
  expect(answers).toEqual(
    characters.map(([name, one]) => [
      name,
      'invalid',
      'invalid',
      'styled',
      [
        ['ab', false],
        [one, true],
        ['cd', false],
      ],
    ]),
  )
})
