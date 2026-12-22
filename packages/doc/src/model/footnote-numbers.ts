import { child, element, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { numberText } from './number-text.ts'
import { drop, idOf, put, setting, valueOf, wholeOf } from './tree.ts'

export interface NoteRule {
  readonly format: string
  readonly start: number
  readonly restart: string
}
export function footnoteRule(doc: DocReader, properties: Element | undefined): NoteRule {
  const own = child(properties, 'w:footnotePr')
  const defaults = child(doc.tree(doc.related('settings') ?? ''), 'w:footnotePr')
  const read = (key: string) => valueOf(own, key) ?? valueOf(defaults, key)
  const start = wholeOf(read('w:numStart')) ?? 1
  return {
    format: read('w:numFmt') ?? 'decimal',
    start: start > 0 && start <= 32767 ? start : 1,
    restart: read('w:numRestart') ?? 'continuous',
  }
}
export function withFootnoteRule(properties: Element, rule: NoteRule | null | undefined) {
  if (rule === undefined) return properties
  const prior = child(properties, 'w:footnotePr')
  if (rule === null && !prior) return properties
  const retained = drop(prior ?? element('w:footnotePr'), 'w:numFmt', 'w:numStart', 'w:numRestart')
  if (rule === null)
    return retained.children.length === 0 && Object.keys(retained.attributes).length === 0
      ? drop(properties, 'w:footnotePr')
      : put(properties, retained)
  const rest = [...retained.children]
  const after = rest.findIndex((c) => typeof c !== 'string' && c.name === 'w:pos') + 1
  rest.splice(
    after,
    0,
    setting('w:numFmt', rule.format),
    setting('w:numStart', rule.start),
    setting('w:numRestart', rule.restart),
  )
  return put(properties, withChildren(retained, rest))
}
interface NoteMark extends NoteRule {
  readonly node: Element
  readonly reference: string
  readonly offset: number
  readonly section: number
  readonly label: string
}
export function footnoteMarks(doc: DocReader): ReadonlyMap<string, NoteMark> {
  const entries = new Map<string, NoteMark>()
  if (doc.related('footnotes') === undefined) return entries
  let next: number | undefined
  for (const section of doc.sections) {
    const rule = footnoteRule(doc, section.properties)
    if (rule.restart === 'eachSect') next = undefined
    for (const block of doc.blocks.slice(section.from, section.to)) {
      if (!doc.holds(block.element).notes) continue
      for (const p of doc.paragraphsOf(block.element)) {
        const id = idOf(p)
        if (id === undefined || !doc.holds(p).notes) continue
        for (const piece of doc.inline(p).pieces) {
          const node = piece.node
          if (piece.deleted !== undefined || piece.kind !== 'note' || node.name !== 'w:footnoteReference') continue
          const key = node.attributes['w:id']
          if (key === undefined || entries.has(key)) continue
          const own = node.attributes['w:customMarkFollows'] !== undefined
          const current: number = next ?? rule.start
          entries.set(key, {
            ...rule,
            node,
            reference: id,
            offset: piece.from,
            section: section.number,
            label: own ? '' : numberText(current, rule.format),
          })
          if (!own) next = current + 1
        }
      }
    }
  }
  return entries
}
export function footnoteLabels(doc: DocReader): ReadonlyMap<Element, string> | undefined {
  const labels = new Map<Element, string>()
  for (const mark of footnoteMarks(doc).values()) {
    if (mark.restart !== 'continuous' && mark.restart !== 'eachSect') return
    if (mark.label !== '') labels.set(mark.node, mark.label)
  }
  return labels
}

export function footnoteDetails(doc: DocReader, note: Element) {
  const entry = footnoteMarks(doc).get(note.attributes['w:id'] ?? '')
  if (!entry) return
  const { section, reference, offset, format, start, restart, label } = entry
  return {
    kind: 'footnote' as const,
    section,
    reference,
    offset,
    format,
    start,
    restart,
    ...(restart === 'continuous' || restart === 'eachSect' ? { label } : {}),
  }
}
