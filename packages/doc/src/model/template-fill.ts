import { isRefusal, refuse } from '@office/core'
import { child, everyElement, mapElements, withChildren, type Element, type Node } from '@office/ooxml'
import { cutField } from './fields.ts'
import { paragraphsIn } from './flow.ts'
import { copied, kept } from './fragment-copy.ts'
import { fragmentPart, kinds } from './fragments.ts'
import type { BlockId } from './ids.ts'
import type { Making } from './making.ts'
import { eachControl, eachOf, storedTemplate } from './sections.ts'
import { shownValue, withSlots, type Slot, type SlotValue } from './slots.ts'
import type { Step } from './steps.ts'
import { insteadOf, putting, seatBefore, type Invalid } from './targets.ts'
import type { FoundSection, Template } from './template-slots.ts'
import { idOf, sameTree } from './tree.ts'

export type Row = Readonly<Record<string, SlotValue>>
export type Values = Readonly<Record<string, SlotValue | readonly Row[]>>
export interface Given {
  readonly values: Values
  readonly requireAll: boolean
}
const holds: ReadonlySet<string> = new Set(['w:tbl', 'w:tr', 'w:tc', 'w:sdt', 'w:sdtContent', 'w:customXml'])
const textFrom =
  (row: Values, requireAll: boolean) =>
  (slot: Slot): string | undefined => {
    const value = Object.hasOwn(row, slot.name) ? row[slot.name] : undefined
    if (value === undefined || typeof value === 'object') {
      if (value === null) return ''
      return requireAll && slot.optional ? '' : undefined
    }
    const shown = shownValue(slot, value)
    return 'text' in shown ? shown.text : undefined
  }
function sectionFor(
  making: Making,
  section: FoundSection,
  rows: readonly Row[],
  requireAll: boolean,
  table: Element | undefined,
): Element | Invalid {
  const { doc } = making,
    { name, kind, was } = section,
    [there] = was,
    again = there !== undefined && eachOf(there) !== undefined ? there : undefined,
    library = making.library()
  if (again === undefined) {
    const ids = new Set(was.flatMap((e) => [...paragraphsIn([e])]).flatMap((p) => idOf(p) ?? []))
    if (cutField(doc, ids) !== undefined) return refuse('invalid', `"${name}" holds a part of a field`)
    const stored = kept(making, library, storedTemplate(section.template, table), `The section "${name}"`)
    if (isRefusal(stored)) return stored
    making.slot('glossary', fragmentPart(name, stored, kinds.sections))
  }
  const template =
      again === undefined ? kept(making, doc.main, section.template, `The section "${name}"`) : section.template,
    from = again === undefined ? doc.main : library,
    made: (readonly Element[])[] = []
  if (isRefusal(template)) return template
  for (const row of rows) {
    const textFor = textFrom(row, requireAll),
      filled = template.map((b) =>
        mapElements(b, (e) => (e.name === 'w:p' ? withSlots(e, textFor, making.number) : e)),
      ),
      copy = copied(making, from, filled)
    if (isRefusal(copy)) return copy
    made.push(copy)
  }
  const content = again === undefined ? undefined : child(again, 'w:sdtContent')
  return eachControl(section, made, kind, {
    control: (again === undefined ? undefined : idOf(again)) ?? making.block(),
    content: (content === undefined ? undefined : idOf(content)) ?? making.block(),
    number: making.number(),
    next: making.block,
  })
}
export function fillSteps(
  making: Making,
  template: Template,
  { values, requireAll }: Given,
): readonly Step[] | Invalid {
  const { doc } = making,
    textFor = textFrom(values, requireAll),
    sections = new Map(template.sections.flatMap((s) => s.was.map((e) => [e, s] as const))),
    refusals: Invalid[] = [],
    steps: Step[] = [],
    gone: BlockId[] = []
  const section = (e: Element, table?: Element): readonly Element[] | undefined => {
    const its = sections.get(e),
      rows = its === undefined ? undefined : values[its.name]
    if (its === undefined || typeof rows !== 'object' || rows === null) return undefined
    if (its.was[0] !== e) return []
    const next = sectionFor(making, its, rows, requireAll, table)
    if (isRefusal(next)) refusals.push(next)
    return isRefusal(next) ? [e] : [next]
  }
  const rebuilt = (e: Element, table?: Element): Element => {
    if (sections.has(e)) return e
    if (e.name === 'w:p') return withSlots(e, textFor, making.number)
    if (!holds.has(e.name)) return e
    const home = e.name === 'w:tbl' ? e : e.name === 'w:tc' ? undefined : table
    return withChildren(
      e,
      e.children.flatMap((c): readonly Node[] =>
        typeof c === 'string' ? [c] : (section(c, home) ?? [rebuilt(c, home)]),
      ),
    )
  }
  const changed = (next: Element): readonly Element[] => {
    const id = idOf(next)
    return id === undefined || sameTree(doc.find(id), next) ? [] : [next]
  }
  const rewrite = (next: Element): readonly Step[] =>
    insteadOf(
      doc,
      [...everyElement(next)].some((e) => eachOf(e) !== undefined)
        ? changed(next)
        : [...paragraphsIn([next])].flatMap(changed),
    )
  for (const e of doc.body.blocks) {
    const [next] = section(e) ?? [rebuilt(e)],
      id = idOf(e)
    if (next === e || id === undefined) continue
    if (sections.has(e) && eachOf(e) === undefined) gone.push(id)
    else if (next !== undefined) steps.push(...rewrite(next))
    if (next === undefined || idOf(next) === id) continue
    const seat = seatBefore(doc, id)
    if (isRefusal(seat)) return seat
    steps.push(putting(seat, [next]))
  }
  for (const story of doc.stories)
    if (story.path !== doc.main) steps.push(...story.blocks.flatMap((b) => rewrite(rebuilt(b))))
  const [refused] = refusals
  if (refused !== undefined) return refused
  return gone.length === 0 ? steps : [...steps, { kind: 'take', ids: gone }]
}
