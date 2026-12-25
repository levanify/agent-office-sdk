import { defineFunction } from '../../values/define-function.ts'
import { groupsOf, searched } from '../../values/regex.ts'
import { Block, failures, type Value } from '../../values/value.ts'

export const regexextract = defineFunction({
  name: 'REGEXEXTRACT',
  takes: ['text', 'text', 'number??', 'number??'],
  gives: 'block',
  errors: 'passed',
  calculate: (desk, text, pattern, mode = 0, sensitivity = 0) =>
    searched(desk, text, pattern, sensitivity, ({ matcher }): Value => {
      const which = Math.trunc(mode)
      if (which < 0 || which > 2) return failures.value
      const found = matcher.all(which === 1 ? Infinity : 1),
        first = found[0]
      if (first === undefined) return failures.missing
      if (which === 0) return matcher.text(first.from, first.to)
      if (which === 1)
        return new Block(
          found.length,
          1,
          found.map((one) => matcher.text(one.from, one.to)),
        )
      const groups = groupsOf(matcher, first)
      return groups.length === 0 ? failures.value : new Block(1, groups.length, groups)
    }),
})
