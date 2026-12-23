import { child, elementsOf, everyElement, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { paragraphsIn } from './flow.ts'
import { fragmentsIn, kinds, textsOf } from './fragments.ts'
import { eachOf, sectionsIn, strayMarks, templateOf, type Kind, type Problem, type Section } from './sections.ts'
import { writtenIn } from './placeholders.ts'
import { slotsIn, type SlotFound } from './slots.ts'
import { addressOfBlock } from './targets.ts'
import { idOf } from './tree.ts'

export interface FoundSlot extends SlotFound {
  readonly is: 'slot'
  readonly at: Element
  readonly within?: string
}
export interface FoundSection extends Section {
  readonly is: 'section'
  readonly at: Element
  readonly kind: Kind
}
export interface Template {
  readonly slots: readonly FoundSlot[]
  readonly sections: readonly FoundSection[]
  readonly problems: readonly Problem[]
  readonly order: readonly (FoundSlot | FoundSection)[]
}
export function templateIn(doc: DocReader): Template {
  const order: (FoundSlot | FoundSection)[] = [],
    problems: Problem[] = [],
    stored = new Map(fragmentsIn(doc, kinds.sections).map((f) => [f.name, f.blocks]))
  const paragraph = (p: Element, within?: string): void => {
    for (const slot of slotsIn(p)) {
      if (slot.wrong !== undefined) problems.push({ at: p, says: `"${slot.slot.name}" ${slot.wrong}` })
      if (within === undefined || slot.filled === undefined)
        order.push({ is: 'slot', ...slot, at: p, ...(within === undefined ? {} : { within }) })
    }
    if (within === undefined)
      for (const mark of strayMarks(p))
        problems.push({ at: p, says: `Put ${mark} in a paragraph of its own in the body, or in a table row` })
  }
  const walk = (siblings: readonly Element[], kind: Kind, home: Element | undefined): void => {
    const { sections, problems: wrong } = sectionsIn(siblings, kind),
      inside = new Map(sections.flatMap((s) => s.was.map((e) => [e, s] as const)))
    problems.push(...wrong)
    for (const e of siblings) {
      const section = inside.get(e),
        each = section === undefined ? eachOf(e) : undefined,
        at = kind === 'rows' ? (home ?? e) : e
      if (section !== undefined) {
        if (section.was[0] !== e) continue
        order.push({ is: 'section', ...section, at, kind })
        for (const p of section.template.flatMap((b) => (b.name === 'w:tr' ? rowLines(b) : [...paragraphsIn([b])]))) {
          for (const slot of slotsIn(p))
            if (slot.wrong !== undefined) problems.push({ at, says: `"${slot.slot.name}" ${slot.wrong}` })
          for (const mark of strayMarks(p))
            problems.push({ at, says: `${mark} stands inside {{#${section.name}}}. One section cannot hold another` })
        }
      } else if (each !== undefined) {
        const blocks = stored.get(each.name),
          content = elementsOf(child(e, 'w:sdtContent') ?? e),
          first = content.flatMap((c) => [...paragraphsIn([c])]).at(0)
        if (blocks === undefined) problems.push({ at, says: `The template of "${each.name}" is no longer in the file` })
        order.push({ is: 'section', ...each, template: templateOf(blocks ?? [], kind), at: first ?? at, kind })
        for (const p of content.flatMap((c) => (c.name === 'w:tr' ? rowLines(c) : [...paragraphsIn([c])])))
          paragraph(p, each.name)
      } else if (e.name === 'w:p') {
        if (!wrong.some((w) => w.at === e)) paragraph(e)
      } else if (e.name === 'w:tbl') walk(elementsOf(e), 'rows', e)
      else if (e.name === 'w:tr' || e.name === 'w:tc') walk(elementsOf(e), 'blocks', undefined)
      else if (e.name === 'w:sdt' || e.name === 'w:sdtContent' || e.name === 'w:customXml')
        walk(elementsOf(e), kind, home)
    }
  }
  for (const story of doc.stories) {
    if (story.path === doc.main) walk(story.blocks, 'blocks', undefined)
    else for (const p of paragraphsIn(story.blocks)) paragraph(p)
  }
  const sections = order.flatMap((x) => (x.is === 'section' ? [x] : [])),
    seen = new Set<string>()
  for (const { name, at } of sections) {
    if (seen.has(name)) problems.push({ at, says: `There are two sections "${name}"` })
    seen.add(name)
  }
  return { slots: order.flatMap((x) => (x.is === 'slot' ? [x] : [])), sections, problems, order }
}
const bracesIn = (p: Element): readonly { readonly said: string; readonly at: number }[] =>
  [...writtenIn(p).text.matchAll(/\{\{[^{}]*[^{}\s][^{}]*\}\}/g)].map(({ 0: said, index }) => ({ said, at: index }))
function unfillableIn(p: Element): readonly Problem[] {
  const read = new Set(slotsIn(p).map((s) => s.from)),
    marks = strayMarks(p),
    boxed = [...everyElement(p)].flatMap((e) => (e.name === 'w:txbxContent' ? [...paragraphsIn(elementsOf(e))] : []))
  return [
    ...bracesIn(p)
      .filter(({ said, at }) => !read.has(at) && !marks.includes(said))
      .map(({ said }) => ({
        at: p,
        says: `"${said.slice(0, 80)}" is no slot. Write 1 to 32 letters, digits or _ between the braces, and start with a letter`,
      })),
    ...boxed.flatMap(bracesIn).map(({ said }) => ({
      at: p,
      says: `"${said.slice(0, 80)}" stands in a text box, where no slot is filled. Move it out of the box`,
    })),
  ]
}
export const unfillable = (doc: DocReader): readonly Problem[] =>
  doc.stories.flatMap((story) => [...paragraphsIn(story.blocks)].flatMap(unfillableIn))
const rowLines = (row: Element): readonly Element[] =>
  elementsOf(row).flatMap((c) => (c.name === 'w:tc' ? [...paragraphsIn(elementsOf(c))] : []))
export const fieldsOf = (section: Pick<Section, 'template'>) =>
  section.template.flatMap((b) => (b.name === 'w:tr' ? rowLines(b) : [...paragraphsIn([b])])).flatMap(slotsIn)
export const revisionIn = (doc: DocReader): number | undefined => {
  const [held] = fragmentsIn(doc, kinds.data),
    text = held === undefined ? '' : textsOf(held.blocks).join('')
  return /^\d{1,16}$/.test(text) ? Number(text) : undefined
}
export function slotEntries(doc: DocReader) {
  const { order } = templateIn(doc),
    dataRevision = revisionIn(doc)
  return order.map((x) => {
    const base = { id: idOf(x.at) ?? '', place: addressOfBlock(doc, x.at), kind: 'slot' as const }
    if (x.is === 'section')
      return {
        ...base,
        text: '',
        slot: {
          name: x.name,
          type: 'rows' as const,
          state: x.rows === undefined ? ('empty' as const) : ('filled' as const),
          fields: [...new Set(fieldsOf(x).map((f) => f.slot.name))].sort(),
          ...(x.rows === undefined ? {} : { rows: x.rows }),
          ...(dataRevision === undefined ? {} : { dataRevision }),
        },
      }
    const { slot, filled, wrong, within } = x
    return {
      ...base,
      text: filled ?? '{{' + slot.name + '}}',
      slot: {
        name: slot.name,
        type: slot.type,
        state:
          wrong !== undefined
            ? ('invalid' as const)
            : filled === undefined
              ? ('empty' as const)
              : filled === ''
                ? ('blank' as const)
                : ('filled' as const),
        ...(slot.optional ? { optional: true } : {}),
        ...(slot.format === undefined ? {} : { format: slot.format }),
        ...(within === undefined ? {} : { section: within }),
        ...(dataRevision === undefined ? {} : { dataRevision }),
      },
    }
  })
}
