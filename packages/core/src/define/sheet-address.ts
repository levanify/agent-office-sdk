import * as Schema from 'effect/Schema'

export const localCell = Schema.String.check(
  Schema.isPattern(/^(?:[A-Z]{1,2}|[A-W][A-Z]{2}|X[A-E][A-Z]|XF[A-D])[1-9]\d{0,6}$/),
  Schema.makeFilter((address) => Number(address.replace(/^[A-Z]+/, '')) <= 1_048_576),
)
