import { defineFunction } from '../../values/define-function.ts'

export const isbetween = defineFunction({
  name: 'ISBETWEEN', takes: ['number', 'number', 'number', 'truth??', 'truth??'], errors: 'passed',
  calculate: (_, value, lower, upper, includeLower = true, includeUpper = true) =>
    (includeLower ? value >= lower : value > lower) && (includeUpper ? value <= upper : value < upper),
})
