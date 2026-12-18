export interface FieldText { readonly text: string; readonly from: number; readonly to: number }
type Field = HTMLTextAreaElement | HTMLInputElement

export const readField = (field: Field): FieldText => ({ text: field.value, from: field.selectionStart ?? field.value.length, to: field.selectionEnd ?? field.value.length })
export function fillField(field: Field, { text, from, to }: FieldText): void {
  field.value = text
  field.setSelectionRange(from, to)
}
export function writeField(field: Field, { text, from, to }: FieldText): void {
  const old = field.value
  if (old !== text) {
    const least = Math.min(old.length, text.length)
    let same = 0, tail = 0
    while (same < least && old[same] === text[same]) same++
    while (tail < least - same && old[old.length - 1 - tail] === text[text.length - 1 - tail]) tail++
    const put = text.slice(same, text.length - tail)
    field.setSelectionRange(same, old.length - tail)
    document.execCommand(put === '' ? 'delete' : 'insertText', false, put)
    if (field.value !== text) field.value = text
  }
  if (field.selectionStart !== from || field.selectionEnd !== to) field.setSelectionRange(from, to)
}
export function takeKeys(element: HTMLElement | undefined): void {
  if (element === undefined) return
  if (document.activeElement !== element) element.focus({ preventScroll: true })
  if (element instanceof HTMLTextAreaElement) element.setSelectionRange(element.selectionStart, element.selectionEnd)
}
export const nothingHasKeys = (): boolean => document.activeElement === null || document.activeElement === document.body
export const writingElsewhere = (element: HTMLElement | undefined): boolean => { const { activeElement: active } = document; return active !== element && (active instanceof HTMLInputElement || active instanceof HTMLTextAreaElement) }
