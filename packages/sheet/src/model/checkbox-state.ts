import type { Scalar } from './cell.ts'

export type CheckboxValue = string | number | boolean
export interface CheckboxPair {
  readonly checked: CheckboxValue
  readonly unchecked: CheckboxValue
}
export type CheckboxState = 'checked' | 'unchecked' | 'blank' | 'invalid'

export const checkboxText = (value: CheckboxValue): string =>
  typeof value === 'boolean' ? String(value).toUpperCase() : String(value)
export const looksAlike = ({ checked, unchecked }: CheckboxPair): boolean =>
  checkboxText(checked).toLowerCase() === checkboxText(unchecked).toLowerCase()
const holds = (choice: CheckboxValue, value: Scalar): boolean =>
  typeof choice === 'string' && typeof value === 'string'
    ? choice.toLowerCase() === value.toLowerCase()
    : choice === value

export function checkboxState({ checked, unchecked }: CheckboxPair, value: Scalar): CheckboxState {
  if (value === null) return 'blank'
  return holds(checked, value) ? 'checked' : holds(unchecked, value) ? 'unchecked' : 'invalid'
}
