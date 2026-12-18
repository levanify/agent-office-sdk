import { defineFunction } from '../../values/define-function.ts'
import { toTruth } from '../../values/reading.ts'
import { failures } from '../../values/value.ts'

export const ifs = defineFunction({
  name: 'IFS', takes: [], again: ['value', 'later'], gives: 'range', errors: 'passed',
  calculate: (_, pairs) => {
    for (const [test, result] of pairs) {
      const truth = toTruth(test)
      if (typeof truth !== 'boolean') return truth
      if (truth) return result()
    }
    return failures.missing
  },
})
