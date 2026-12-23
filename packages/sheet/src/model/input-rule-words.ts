import type { InputRule } from './sheet-parts.ts'

type AllowWord = 'anything' | 'wholeNumber' | 'number' | 'list' | 'date' | 'time' | 'textLength' | 'formula'
export const allows: Readonly<Record<InputRule['kind'], AllowWord>> = {
  none: 'anything',
  whole: 'wholeNumber',
  decimal: 'number',
  list: 'list',
  date: 'date',
  time: 'time',
  textLength: 'textLength',
  custom: 'formula',
}
export const actsWhenWrong: Readonly<Record<InputRule['strict'], 'stop' | 'warn' | 'mention'>> = {
  stop: 'stop',
  warning: 'warn',
  information: 'mention',
}
