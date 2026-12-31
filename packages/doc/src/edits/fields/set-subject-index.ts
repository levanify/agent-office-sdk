import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { child, element, elementsOf, everyElement, withChildren, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import {
  indexHeading,
  indexLine,
  indexRow,
  isIndexLine,
  isIndexMark,
  languageOf,
  markFor,
  markIn,
  orderedMarks,
  sortLanguage,
  subjectLevels,
  type IndexMark,
  type SortLanguage,
} from '../../model/index-marks.ts'
import { Making } from '../../model/making.ts'
import { At, fresh, paragraphAt, putting, seatAt } from '../../model/targets.ts'
import { stepsBetween } from '../../model/text-steps.ts'
import { idOf, withId } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

export const setSubjectIndex = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setSubjectIndex',
  says: 'Mark a body paragraph at its start with one to three subject levels, or remove to unmark it. Without at and levels, refresh the index or remove it with all marks.',
  input: taking({
    at: Schema.optional(At),
    levels: Schema.optional(subjectLevels),
    collation: Schema.optional(sortLanguage),
    remove: Schema.optional(Schema.Literal(true)),
  }),
  resolve: (doc, { at, levels, collation, remove }, context) => {
    if ((at === undefined) !== (levels === undefined) || (remove && collation !== undefined))
      return refuse('invalid', 'Use at and levels together. Change sorting separately from removal.')
    const target = at === undefined ? undefined : paragraphAt(doc, at)
    if (isRefusal(target)) return target
    if (
      target !== undefined &&
      (doc.storyOf(target.id)?.path !== doc.main || doc.storyOf(target.id)?.pathTo(target.id).length !== 1)
    )
      return refuse('invalid', 'Choose a body paragraph outside a table or content control')
    const making = new Making(doc, context)
    const prior: Element[] = [],
      marks: IndexMark[] = []
    const occupied = new Set<string>(),
      names = new Set<string>()
    const reserved = new Set<string>()
    for (const story of doc.stories)
      for (const block of story.blocks) {
        if (!doc.holds(block).bookmarks) continue
        for (const item of everyElement(block)) {
          if (item.name === 'w:bookmarkStart') reserved.add(item.attributes['w:name'] ?? '')
          if (item.name === 'w:bookmarkStart' || item.name === 'w:bookmarkEnd')
            occupied.add(item.attributes['w:id'] ?? '')
        }
      }
    let next = 0
    while (occupied.has(String(next))) next++
    let language: SortLanguage | undefined,
      position = -1,
      found = false,
      section = 0
    const damaged = () =>
      refuse(
        'invalid',
        'The subject index contains other content or an altered mark. Resolve it before rebuilding the index.',
      )
    for (const [i, block] of doc.blocks.entries()) {
      const p = block.element
      if (block.kind !== 'paragraph') continue
      if (doc.sections[section]?.to === i) section++
      const nodes = elementsOf(p)
      const line = nodes.find(isIndexLine)
      if (line !== undefined) {
        if (target?.id === block.id) return refuse('invalid', 'Mark the text outside the subject index')
        if (nodes.length !== 1 || doc.storyOf(block.id)?.pathTo(block.id).length !== 1) return damaged()
        if (prior.length === 0) {
          language = languageOf(line)
          if (language === undefined) return damaged()
        } else if (i !== position + 1 || !indexRow(line)) return damaged()
        prior.push(p)
        position = i
        continue
      }
      const drop = new Set<Element>()
      for (const node of nodes.filter(isIndexMark)) {
        const mark = markIn(node)
        if (!mark || names.has(mark.name)) return damaged()
        names.add(mark.name)
        const same = target?.id === block.id && levels?.join(':') === mark.levels.join(':')
        if (same && remove === undefined) return refuse('invalid', 'This paragraph already carries that subject mark')
        if (remove && (target === undefined || same)) {
          found = true
          drop.add(node)
        } else marks.push({ ...mark, section: section + 1 })
      }
      if (drop.size !== 0)
        making.change(block.id, (old) =>
          withChildren(
            old,
            old.children.filter((e) => typeof e === 'string' || !drop.has(e)),
          ),
        )
      if (target?.id === block.id && levels !== undefined && remove === undefined) {
        const base = '_Idx' + fresh(context).slice(-24)
        let name = base
        for (let serial = 1; reserved.has(name); serial++) name = base + 'x' + serial
        const entry = markFor(String(next), name, levels)
        making.change(block.id, (old) => {
          const props = child(old, 'w:pPr')
          return withChildren(old, [
            ...(props === undefined ? [] : [props]),
            entry,
            ...old.children.filter((n) => n !== props),
          ])
        })
        marks.push({ name, levels, section: section + 1 })
        found = true
      }
    }
    if ((target !== undefined && !found) || (marks.length === 0 && prior.length === 0))
      return refuse('invalid', 'Choose an existing mark or add a subject to a body paragraph')
    if (marks.length > 1000) return refuse('invalid', 'A subject index can have up to 1,000 marks')
    const locale = collation ?? language ?? 'en'
    const lines =
      marks.length === 0
        ? []
        : [indexHeading(locale), ...orderedMarks(marks, locale).map(([name, items]) => indexLine(name, items))]
    const generated = lines.map((line, i) => {
      const previous = prior[i]
      return withId(element('w:p', {}, [line]), (previous === undefined ? undefined : idOf(previous)) ?? making.block())
    })
    if (prior.length > 0) return making.steps(stepsBetween(doc, prior, generated))
    const seat = seatAt(doc, 'end')
    return isRefusal(seat) ? seat : making.steps([putting(seat, generated)])
  },
  example: { at: 'paragraph 1', levels: ['Revenue', 'Sales'] },
})
