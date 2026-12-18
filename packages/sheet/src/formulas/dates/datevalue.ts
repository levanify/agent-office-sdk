import { dayOf } from '../../values/dates.ts'
import { defineFunction } from '../../values/define-function.ts'
import { momentIn } from '../../values/typed-number.ts'
import { failures } from '../../values/value.ts'

const someLeapYear = 2000
export const datevalue = defineFunction({
  name: 'DATEVALUE', takes: ['text'], errors: 'passed', asks: ['day'],
  calculate: (desk, text) => {
    const said = text.trim(), { date1904 } = desk, missesYear = momentIn(said, { date1904 }) === undefined && momentIn(said, { date1904, year: someLeapYear }) !== undefined
    const found = momentIn(said, { date1904, year: missesYear ? dayOf(desk.today, date1904)?.year : undefined })
    return found === undefined || found < 0 ? failures.value : Math.floor(found)
  },
})
