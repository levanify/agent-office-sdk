import { defineStates } from '@office/core'
import type { Spot, SpotKeys } from './choosing.ts'

export type Way = 'quick' | 'full'
export type FieldPlace = 'cell' | 'bar'
export interface Slice { readonly start: number; readonly end: number }
export interface Begin { readonly sheet: string; readonly at: Spot; readonly cell: SpotKeys; readonly text: string; readonly original: string | undefined; readonly way: Way; readonly place: FieldPlace; readonly from?: number; readonly to?: number }
export interface Typing extends Begin { readonly from: number; readonly to: number; readonly pointed: Slice | undefined }
export type TypingEvent =
  | { readonly kind: 'change'; readonly text: string; readonly from: number; readonly to: number }
  | { readonly kind: 'caret'; readonly from: number; readonly to: number }
  | { readonly kind: 'point'; readonly reference: string; readonly more?: boolean }
  | { readonly kind: 'swap'; readonly start: number; readonly end: number; readonly text: string; readonly caret?: number }
  | { readonly kind: 'turnWay' }
  | { readonly kind: 'place'; readonly place: FieldPlace }

export const isFormulaText = (text: string): boolean => /^[=+-]/.test(text) && !/^[+-]?[\d.,]*$/.test(text) || text === '='
const insideText = (text: string): boolean => (text.split('"').length - 1) % 2 === 1
export function mayPoint({ text, from, to, pointed }: Typing): boolean {
  if (!isFormulaText(text)) return false
  if (pointed !== undefined && to === pointed.end) return true
  const before = text.slice(0, from)
  return before !== '' && /[=+\-*/^&<>(,;{:]\s*$/.test(before) && !insideText(before) && !/^[\w$.'![]/.test(text.slice(to))
}
function changed(typing: Typing, text: string, from: number, to: number): Typing {
  if (text === typing.text) return from === typing.from && to === typing.to ? typing : { ...typing, from, to, pointed: typing.pointed !== undefined && to === typing.pointed.end ? typing.pointed : undefined }
  return { ...typing, text, from, to, pointed: undefined }
}
function point(typing: Typing, reference: string, more: boolean): Typing {
  if (!mayPoint(typing)) return typing
  const old = typing.pointed ?? { start: typing.from, end: typing.to }, start = more && typing.pointed !== undefined ? old.end : old.start
  const put = more && typing.pointed !== undefined ? `,${reference}` : reference, end = start + put.length
  return { ...typing, text: typing.text.slice(0, start) + put + typing.text.slice(old.end), from: end, to: end, pointed: { start: end - reference.length, end } }
}
function swap(typing: Typing, event: Extract<TypingEvent, { readonly kind: 'swap' }>): Typing {
  const text = typing.text.slice(0, event.start) + event.text + typing.text.slice(event.end), caret = event.caret ?? event.start + event.text.length
  return changed(typing, text, caret, caret)
}
export const typing = defineStates({
  name: 'typing',
  start: (begin: Begin): Typing => ({ ...begin, from: begin.from ?? begin.text.length, to: begin.to ?? begin.text.length, pointed: undefined }),
  step: (typing: Typing, event: TypingEvent): Typing => {
    switch (event.kind) {
      case 'change': return changed(typing, event.text, event.from, event.to)
      case 'caret': return changed(typing, typing.text, event.from, event.to)
      case 'point': return point(typing, event.reference, event.more === true)
      case 'swap': return swap(typing, event)
      case 'turnWay': return { ...typing, way: typing.way === 'quick' ? 'full' : 'quick' }
      case 'place': return typing.place === event.place ? typing : { ...typing, place: event.place, way: event.place === 'bar' ? 'full' : typing.way }
    }
  },
})
