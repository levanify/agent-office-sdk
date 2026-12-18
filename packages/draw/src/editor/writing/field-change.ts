import type { FieldText } from '../hooks/text-field.ts'

export interface FieldChange { readonly from: number; readonly to: number; readonly text: string }
export function fieldChange(before: FieldText, after: FieldText): FieldChange | undefined {
  if (before.text === after.text) return before.from !== before.to && after.from === after.to && after.to > before.from ? { from: before.from, to: before.to, text: after.text.slice(before.from, before.to) } : undefined
  const least = Math.min(before.text.length, after.text.length), most = Math.min(least, after.text.length - after.to)
  let tail = 0
  while (tail < most && before.text.charCodeAt(before.text.length - 1 - tail) === after.text.charCodeAt(after.text.length - 1 - tail)) tail++
  const limit = Math.min(least - tail, before.from)
  let same = 0
  while (same < limit && before.text.charCodeAt(same) === after.text.charCodeAt(same)) same++
  return { from: same, to: before.text.length - tail, text: after.text.slice(same, after.text.length - tail) }
}
