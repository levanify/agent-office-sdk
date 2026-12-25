import { defineFunction } from '../../values/define-function.ts'
import { replacementOf, searched } from '../../values/regex.ts'
import { fitting } from '../../values/text-length.ts'

export const regexreplace = defineFunction({
  name: 'REGEXREPLACE',
  takes: ['text', 'text', 'text', 'number??', 'number??'],
  errors: 'passed',
  calculate: (desk, text, pattern, replacement, occurrence = 0, sensitivity = 0) =>
    searched(desk, text, pattern, sensitivity, (at) => {
      const { matcher } = at,
        which = Math.trunc(occurrence),
        all = matcher.all(which > 0 ? which : Infinity),
        chosen = which === 0 ? all : all.slice(which > 0 ? which - 1 : which).slice(0, 1),
        wanted = which < 0 && -which > all.length ? [] : chosen,
        written = replacementOf(at, replacement)
      let done = '',
        from = 0
      for (const one of wanted) {
        done += matcher.text(from, one.from) + written(one)
        from = one.to
      }
      return fitting(done + matcher.text(from, matcher.length))
    }),
})
