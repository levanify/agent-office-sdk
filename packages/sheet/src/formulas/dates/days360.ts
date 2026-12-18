import { dayGiven, isLastOfMonth, type Day } from '../../values/calendar.ts'
import { days30 } from '../../values/day-count.ts'
import { defineFunction } from '../../values/define-function.ts'

function american(from: Day, to: Day): number {
  const start = isLastOfMonth(from) ? 30 : from.day
  return days30(from, start, to, to.day === 31 && start >= 30 ? 30 : to.day)
}
export const days360 = defineFunction({
  name: 'DAYS360', takes: ['number', 'number', 'truth?'], errors: 'passed',
  calculate: (desk, start, end, european = false) => {
    const from = dayGiven(desk, start), to = dayGiven(desk, end)
    if ('error' in from) return from
    if ('error' in to) return to
    return european ? days30(from, Math.min(from.day, 30), to, Math.min(to.day, 30)) : american(from, to)
  },
})
