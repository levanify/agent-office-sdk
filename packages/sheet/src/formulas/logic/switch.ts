import { equal } from '../../values/comparing.ts'
import { defineFunction } from '../../values/define-function.ts'
import { Block, Range, failures, isFailure } from '../../values/value.ts'

export const switch_ = defineFunction({
  name: 'SWITCH', takes: ['value', 'later', 'later', 'later*'], gives: 'range', errors: 'passed',
  calculate: (desk, wanted, first, result, more) => {
    const choices = [first, result, ...more]
    if (isFailure(wanted)) return wanted
    for (let i = 0; i + 1 < choices.length; i += 2) {
      const given = choices[i]?.() ?? null
      if (given instanceof Block && given.rows * given.columns > 1 || given instanceof Range && !given.single) return desk.onlyExcelKnows()
      const value = desk.one(given)
      if (isFailure(value)) return value
      if (equal(wanted, value)) return choices[i + 1]?.() ?? null
    }
    return choices.length % 2 === 0 ? failures.missing : choices.at(-1)?.() ?? null
  },
})
