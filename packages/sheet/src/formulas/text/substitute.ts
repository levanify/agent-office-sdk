import { defineFunction } from '../../values/define-function.ts'
import { fitting, longestText } from '../../values/text-length.ts'
import { failures } from '../../values/value.ts'

export const substitute = defineFunction({
  name: 'SUBSTITUTE', takes: ['text', 'text', 'text', 'number??'], errors: 'passed',
  calculate: (_, text, old, next, which) => {
    if (which !== undefined && which < 1) return failures.value
    if (old === '') return text
    const parts = text.split(old), at = which === undefined ? undefined : Math.trunc(which)
    if (at === undefined) return text.length + (parts.length - 1) * (next.length - old.length) > longestText ? failures.value : parts.join(next)
    return at >= parts.length ? text : fitting(parts.slice(0, at).join(old) + next + parts.slice(at).join(old))
  },
})
