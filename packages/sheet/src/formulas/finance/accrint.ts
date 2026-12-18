import { defineFunction } from '../../values/define-function.ts'
import { dayGiven, type Day } from '../../values/calendar.ts'
import { couponFrom, frequencyFrom, periodLength } from '../../values/coupons.ts'
import { basisFrom, daysBetween } from '../../values/day-count.ts'
import { failures } from '../../values/value.ts'

export const accrint = defineFunction({
  name: 'ACCRINT', takes: ['strict', 'strict', 'strict', 'strict', 'strict??', 'strict', 'strict?', 'truth?'], errors: 'passed',
  calculate: (desk, issued, firstPaid, settled, rate, par = 1000, often, how, sinceIssue = true) => {
    const issue = dayGiven(desk, issued), first = dayGiven(desk, firstPaid), settlement = dayGiven(desk, settled), frequency = frequencyFrom(often), basis = basisFrom(how)
    if ('error' in issue) return issue
    if ('error' in first) return first
    if ('error' in settlement) return settlement
    if (frequency === undefined || basis === undefined || rate <= 0 || par <= 0 || issue.serial >= settlement.serial) return failures.number
    const months = 12 / frequency, couponAt = (place: number): Day | undefined => couponFrom(first, place * months), each = rate * par / frequency
    const beforeFirst = couponAt(-1)
    if (beforeFirst === undefined) return failures.number
    const usual = periodLength(beforeFirst, first, frequency, basis)
    if (!sinceIssue && first.serial < settlement.serial) return each * daysBetween(issue, settlement, basis) / usual
    let place = Math.floor(((issue.year - first.year) * 12 + issue.month - first.month) / months) + 1, previous = couponAt(place)
    while (previous !== undefined && previous.serial > issue.serial) previous = couponAt(--place)
    let periods = 0
    while (previous !== undefined && previous.serial < settlement.serial) {
      const next = couponAt(++place)
      if (next === undefined) return failures.number
      if (issue.serial <= previous.serial && next.serial <= settlement.serial) periods++
      else periods += daysBetween(issue.serial > previous.serial ? issue : previous, settlement.serial < next.serial ? settlement : next, basis) / (previous.serial >= first.serial ? usual : periodLength(previous, next, frequency, basis))
      previous = next
    }
    return previous === undefined ? failures.number : each * periods
  },
})
