import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { child, element, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { listed, paragraphSettings } from '../../model/content-blocks.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { withTask } from '../../model/list-task.ts'
import { Making } from '../../model/making.ts'
import { BulletInput } from '../../model/style-input.ts'
import { At, insteadOf, paragraphAt } from '../../model/targets.ts'
import { idOf, put, setting, valueOf, withProperties } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

const inList = (p: Element, list: string, level: number): Element =>
  withProperties(p, 'w:pPr', (s) =>
    put(s, element('w:numPr', {}, [setting('w:ilvl', level), setting('w:numId', list)])),
  )
export const setList = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setList',
  says: 'Makes a list of paragraphs, changes their level, joins them to another list, or restarts its numbers. checked alone marks one task complete or incomplete. "none" takes them out of a list',
  input: taking({
    paragraphs: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(5_000)),
    list: Schema.optional(BulletInput),
    level: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(9))),
    checked: Schema.optional(
      Schema.Boolean.annotate({ description: 'Set the completion state of one list paragraph' }),
    ),
    continues: Schema.optional(At.annotate({ description: 'A paragraph of the list that these should go on with' })),
    restartAt: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(32_767)).annotate({
        description: 'The first of these gets this number, and the rest of its list follows',
      }),
    ),
  }),
  resolve: (doc, input, context) => {
    if (input.list !== undefined && input.continues !== undefined)
      return refuse('invalid', 'Choose an existing list to continue or a new list, not both')
    const making = new Making(doc, context),
      found = new Set<Element>(),
      { formatting } = doc
    if (input.checked !== undefined) {
      const [address] = input.paragraphs
      if (
        address === undefined ||
        input.paragraphs.length !== 1 ||
        input.list !== undefined ||
        input.continues !== undefined ||
        input.level !== undefined ||
        input.restartAt !== undefined
      )
        return refuse('invalid', 'Set checked on one existing item at a time without changing its list')
      const item = paragraphAt(doc, address)
      if (isRefusal(item)) return item
      const { element, spot, id } = item
      if (
        spot.words !== undefined ||
        spot.inside !== undefined ||
        spot.drawing !== undefined ||
        doc.blockAt(id) === undefined ||
        doc.storyOf(id)?.pathTo(id).length !== 1 ||
        formatting.paragraph(element).list === undefined
      )
        return refuse('invalid', 'Choose a whole list paragraph in the document body')
      const changed = withTask(element, id, input.checked)
      return isRefusal(changed) ? changed : making.steps(changed === element ? [] : insteadOf(doc, [changed]))
    }
    for (const address of input.paragraphs) {
      const p = paragraphAt(doc, address)
      if (isRefusal(p)) return p
      if (found.has(p.element)) return refuse('invalid', `${address} is named twice`)
      found.add(p.element)
    }
    const other = input.continues === undefined ? undefined : paragraphAt(doc, input.continues)
    if (isRefusal(other)) return other
    const joined = other === undefined ? undefined : formatting.paragraph(other.element).list
    if (other !== undefined && joined === undefined)
      return refuse('invalid', `${input.continues ?? ''} is not in a list`)
    const next = new Map<string, Element>()
    for (const p of found) {
      const before = formatting.paragraph(p).list,
        settings = child(p, 'w:pPr') ?? element('w:pPr')
      if (joined !== undefined) {
        next.set(idOf(p) ?? '', inList(p, joined.list, (input.level ?? joined.level + 1) - 1))
        continue
      }
      if (input.list !== undefined) {
        const made = paragraphSettings(making, settings, undefined, {
          bullet: input.list,
          level: input.level ?? (before === undefined ? 1 : before.level + 1),
        })
        if (isRefusal(made)) return made
        next.set(
          idOf(p) ?? '',
          withProperties(p, 'w:pPr', () => made),
        )
        continue
      }
      if (before === undefined)
        return refuse('invalid', 'That paragraph is not in a list. Say which bullet or numbering')
      const level = input.level === undefined ? before.level : input.level - 1,
        made =
          input.level === undefined
            ? settings
            : valueOf(child(settings, 'w:numPr'), 'w:numId') === undefined
              ? child(inList(p, before.list, level), 'w:pPr')
              : listed(making, settings, { level: input.level })
      if (isRefusal(made)) return made
      next.set(
        idOf(p) ?? '',
        withProperties(p, 'w:pPr', () => made ?? settings),
      )
    }
    if (input.restartAt !== undefined) {
      const [first] = found,
        id = first === undefined ? undefined : idOf(first),
        place = first === undefined ? undefined : formatting.paragraph(next.get(id ?? '') ?? first).list
      if (first === undefined || id === undefined) return refuse('invalid', 'Name at least one paragraph')
      const changed = next.get(id) ?? first,
        list = valueOf(child(child(changed, 'w:pPr'), 'w:numPr'), 'w:numId') ?? place?.list,
        level = place?.level ?? 0,
        start = doc.blockAt(id) ?? 0
      if (list === undefined || list === '0') return refuse('invalid', 'That paragraph is not in a list')
      if (input.list !== undefined)
        return refuse('invalid', 'A new list starts at the number in "list", such as { "numbers": "1.", "from": 4 }')
      const use = making.restarted(list, level, input.restartAt)
      for (const b of doc.blocks.slice(start)) {
        const p = next.get(b.id) ?? b.element,
          at = b.kind === 'paragraph' ? formatting.paragraph(p).list : undefined
        if (at?.list === list) next.set(b.id, inList(p, use, at.level))
      }
      if (!next.has(id)) next.set(id, inList(changed, use, level))
    }
    return making.steps(insteadOf(doc, [...next.values()]))
  },
  example: { paragraphs: ['paragraph 1'], list: { numbers: '1.' } },
})
