import { formatNumber } from '@office/draw'
import { child, element, elementsOf, withChildren, type Element, type Node } from '@office/ooxml'
import { Result } from 'effect'
import { readAs, calendarDate } from '@office/core'
import { readInline, tagOf } from './inline.ts'
import { textNode } from './inline-tree.ts'
import { asWritten, isSlotControl, writtenIn } from './placeholders.ts'
import { runOf } from './text-changes.ts'
import { firstElement, setting } from './tree.ts'
import { clockAnswer } from './word-expressions.ts'

export type SlotValue = string | number | null
export interface Slot {
  readonly name: string
  readonly type: 'text' | 'number' | 'date'
  readonly optional: boolean
  readonly format?: string
}
export interface SlotFound {
  readonly slot: Slot
  readonly from: number
  readonly to: number
  readonly filled?: string
  readonly wrong?: string
}
const dated = (value: string, format = 'd MMMM yyyy'): string | undefined =>
  clockAnswer(`DATE \\@ "${format}"`, value + 'T00:00:00Z')
function slotOf([, name = '', optional, type = 'text', format]: readonly (string | undefined)[]): SlotFound['slot'] {
  return {
    name,
    type: type.startsWith('n') ? 'number' : type.startsWith('d') ? 'date' : 'text',
    optional: optional !== undefined,
    ...(format === undefined ? {} : { format }),
  }
}
function why(slot: Slot, type: string | undefined): string | undefined {
  const { format } = slot
  if (type !== undefined && type !== 'number' && type !== 'date') return `has the unknown type "${type}"`
  if (slot.type === 'date' && dated('2026-01-01', format) === undefined)
    return `has the unknown date format "${format ?? ''}"`
  return slot.type === 'number' && format !== undefined && !/^(?=.*[0#])[-0#,.%$€£¥ ()+]+$/.test(format)
    ? `has the unknown number format "${format}"`
    : undefined
}
const tag = ({ name, type, optional, format }: Slot): string =>
  `ao-slot:${name}${optional ? '?' : ''}${type === 'text' ? '' : ':' + type.slice(0, 1)}${format === undefined ? '' : ':' + format}`
const tagged = (control: Element): Slot | undefined => {
  const match = /^ao-slot:([A-Za-z][A-Za-z0-9_]{0,31})(\?)?(?::([nd])(?::(.{1,20}))?)?$/.exec(tagOf(control) ?? '')
  return match === null ? undefined : slotOf(match)
}
export function slotsIn(paragraph: Element): readonly SlotFound[] {
  const { text, controls } = writtenIn(paragraph)
  const written = [
    ...text.matchAll(/\{\{([A-Za-z][A-Za-z0-9_]{0,31})(\?)?(?::([A-Za-z]{1,20})(?::([^{}]{1,20}))?)?\}\}/g),
  ].map((match): SlotFound => {
    const slot = slotOf(match),
      wrong = why(slot, match[3])
    return { slot, from: match.index, to: match.index + match[0].length, ...(wrong === undefined ? {} : { wrong }) }
  })
  const held = controls.flatMap(({ node, from }): readonly SlotFound[] => {
    const slot = tagged(node),
      content = child(node, 'w:sdtContent')
    return slot === undefined || content === undefined
      ? []
      : [{ slot, from, to: from + 1, filled: readInline(content).text.replaceAll('\v', '\n') }]
  })
  return [...written, ...held].sort((a, b) => a.from - b.from)
}
export function shownValue(
  { type, optional, format }: Slot,
  value: SlotValue,
): { readonly text: string } | { readonly wrong: string } {
  if (value === null) return optional ? { text: '' } : { wrong: 'cannot be blank' }
  if (type === 'text') return typeof value === 'string' ? { text: asWritten(value) } : { wrong: 'takes text' }
  if (type === 'number') {
    if (typeof value !== 'number') return { wrong: 'takes a number' }
    return { text: format === undefined ? String(value) : formatNumber(value, format).text }
  }
  const date = readAs(calendarDate, value),
    text = Result.isSuccess(date) ? dated(date.success, format) : undefined
  return text === undefined ? { wrong: 'takes a date such as 2026-12-18' } : { text }
}
const control = (slot: Slot, text: string, look: Element | undefined, number: () => string): Element =>
  element('w:sdt', {}, [
    element('w:sdtPr', {}, [
      setting('w:alias', slot.name),
      setting('w:tag', tag(slot)),
      setting('w:id', number()),
      element('w:text', { 'w:multiLine': '1' }),
    ]),
    element('w:sdtContent', {}, [runOf(text, look)]),
  ])
export function withSlots(
  paragraph: Element,
  textFor: (slot: Slot) => string | undefined,
  number: () => string,
): Element {
  const written = writtenIn(paragraph),
    all = slotsIn(paragraph),
    seats = all.flatMap(({ slot, from, to, filled }) => {
      const text = filled === undefined ? textFor(slot) : undefined
      return text === undefined ? [] : [{ slot, from, to, text }]
    }),
    spots = new Map(written.words.map((w) => [w.node, w]))
  const split = (run: Element): readonly Element[] => {
    const look = child(run, 'w:rPr'),
      out: Element[] = []
    let held: readonly Element[] = []
    const flush = () => {
      if (held.length > 0) out.push(withChildren(run, look === undefined ? held : [look, ...held]))
      held = []
    }
    for (const c of elementsOf(run)) {
      if (c === look) continue
      const spot = spots.get(c),
        end = spot === undefined ? 0 : spot.from + spot.text.length,
        inside = spot === undefined ? [] : seats.filter((s) => s.from < end && s.to > spot.from)
      if (spot === undefined || inside.length === 0) {
        held = [...held, c]
        continue
      }
      let at = spot.from
      const keep = (to: number) => {
        if (to > at) held = [...held, textNode(written.text.slice(at, to))]
      }
      for (const s of inside) {
        keep(s.from)
        if (s.from >= spot.from) {
          flush()
          out.push(control(s.slot, s.text, look, number))
        }
        at = Math.min(end, s.to)
      }
      keep(end)
    }
    flush()
    return out
  }
  const again = (node: Element): Element => {
    const slot = tagged(node),
      text = slot === undefined ? undefined : textFor(slot),
      content = child(node, 'w:sdtContent')
    if (text === undefined || content === undefined || readInline(content).text === text) return node
    const first = firstElement(content, 'w:r'),
      next = withChildren(content, [runOf(text, child(first, 'w:rPr'))])
    return withChildren(
      node,
      node.children.map((c) => (c === content ? next : c)),
    )
  }
  const walk = (e: Element): Element =>
    withChildren(
      e,
      e.children.flatMap((c): readonly Node[] =>
        typeof c === 'string' || c.name === 'w:p'
          ? [c]
          : isSlotControl(c)
            ? [again(c)]
            : c.name === 'w:r'
              ? split(c)
              : [walk(c)],
      ),
    )
  return all.length === 0 ? paragraph : walk(paragraph)
}
