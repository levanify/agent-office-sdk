import type { Reading } from '../changing/typed-text.ts'
import { bracketsAt, wordsIn } from './formula-words.ts'

export function formatOfFormula(formula: string, { dayFirst }: Reading): string | undefined {
  const words = wordsIn(formula).filter((word) => word.kind !== 'space'),
    [equals, called, open] = words
  if (equals?.text !== '=' || called?.kind !== 'function' || open?.kind !== 'open') return undefined
  const close = bracketsAt(words, open.start)?.find((word) => word.kind === 'close'),
    after = close === undefined ? undefined : words.slice(words.indexOf(close) + 1),
    [sign, days, ...more] = after ?? []
  if (after === undefined || more.length > 0) return undefined
  if (sign !== undefined && (!/^[+-]$/.test(sign.text) || days?.kind !== 'number')) return undefined
  const day = dayFirst ? 'd/m/yyyy' : 'm/d/yyyy'
  switch (called.text.toUpperCase()) {
    case 'TODAY':
    case 'DATE':
      return day
    case 'NOW':
      return `${day} h:mm`
    case 'TIME':
      return 'h:mm AM/PM'
    default:
      return undefined
  }
}
