import { defineEdit, isRefusal, refuse } from '@office/core'
import { diagramFields, diagramChanges, orderedDiagram, revisedDiagram } from '@office/draw'
import { everyElement } from '@office/ooxml'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { editableHierarchy, hierarchyRun, saveHierarchy } from '../../model/word-hierarchy.ts'
import { withoutOldCopy } from '../../model/drawing-place.ts'
import { Making } from '../../model/making.ts'
import { roomAt } from '../../model/measures.ts'
import { putAt } from '../../model/outside-revisions.ts'
import { drawingAt } from '../../model/picture-tree.ts'
import { At, paragraphAt, offsetAt, insteadOf } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

const dimension = z.number().min(36).max(1584)
const { layout, nodes } = diagramFields
const input = z.strictObject({
  at: At,
  change: z.discriminatedUnion('action', [
    z.strictObject({ action: z.literal('create'), width: dimension, height: dimension, layout, nodes }),
    ...diagramChanges,
  ]),
})
export type DiagramChange = z.input<typeof input>['change']
export const diagram = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'diagram',
  says: 'Create a Word hierarchy at a paragraph. Add, move, promote, demote, rename or remove nodes at a picture address, or change the layout. Inspect diagram nodes with object at picture 1.',
  refuses: ['invalid', 'deleted', 'changed_since', 'not_allowed', 'unsupported'],
  input,
  resolve: (doc, { at, change }, context) => {
    if (change.action === 'create') {
      const place = paragraphAt(doc, at)
      if (isRefusal(place)) return place
      if (place.spot.drawing !== undefined) return refuse('invalid', 'Select a paragraph for a new diagram')
      const tree = orderedDiagram(change.layout, change.nodes)
      if (!tree) return refuse('invalid', 'Use unique node IDs and acyclic parent links to a root')
      const room = roomAt(doc, place.id)
      if (change.width > room.width || change.height > room.height)
        return refuse('invalid', 'Keep this diagram inside the paragraph column and page')
      const offset = offsetAt(doc, place, {})
      if (isRefusal(offset)) return offset
      const making = new Making(doc, context, doc.storyOf(place.id)?.path)
      const run = hierarchyRun(making, tree, change)
      if (!run) return refuse('invalid', 'This diagram part already exists')
      return making.steps(insteadOf(doc, [putAt(place.element, offset, [run])]))
    }
    const target = drawingAt(doc, at)
    if (isRefusal(target)) return target
    if (
      [...everyElement(target.drawing)].some((e) =>
        ['noSelect', 'noEditPoints', 'noMove', 'noResize', 'noTextEdit', 'locked', 'hidden'].some((k) =>
          ['1', 'true'].includes(e.attributes[k] ?? ''),
        ),
      )
    )
      return refuse('not_allowed', 'This diagram is locked or hidden')
    const model = editableHierarchy(doc, target)
    if (!model) return refuse('unsupported', 'Choose an editable Word hierarchy')
    const next = revisedDiagram(model.tree, change)
    if (!next)
      return refuse(
        'invalid',
        'Choose an existing item, valid sibling slot and parent outside the subtree. Leave at least one root.',
      )
    const making = new Making(doc, context)
    saveHierarchy(making, model, next, target.box)
    return making.steps(insteadOf(doc, [withoutOldCopy(target.element, target.number)]))
  },
  example: {
    at: 'paragraph 1',
    change: {
      action: 'create',
      width: 300,
      height: 144,
      layout: 'down',
      nodes: [
        { id: 1, parent: null, text: 'Sales' },
        { id: 2, parent: 1, text: 'West' },
      ],
    },
  },
})
