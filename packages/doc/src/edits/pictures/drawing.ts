import { defineEdit, documentCanvas, drawingText, isRefusal, refuse } from '@office/core'
import { everyElement } from '@office/ooxml'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { withoutOldCopy } from '../../model/drawing-place.ts'
import { Making } from '../../model/making.ts'
import { roomAt } from '../../model/measures.ts'
import { putAt } from '../../model/outside-revisions.ts'
import { changedDrawing, drawingAt } from '../../model/picture-tree.ts'
import { At, paragraphAt, offsetAt, insteadOf } from '../../model/targets.ts'
import { canvasFrame, canvasRun, changedCanvas, changeBoxWords } from '../../model/word-drawing.ts'
import { asSteps } from '../undo/put-back.ts'
const DrawingInput = z.strictObject({
  at: At,
  change: z.discriminatedUnion('kind', [
    z
      .strictObject({ kind: z.literal('create'), canvas: documentCanvas })
      .describe('Anchor a new canvas to this paragraph'),
    z
      .strictObject({ kind: z.literal('replace'), canvas: documentCanvas })
      .describe('Replace the nodes and connectors of this editable canvas using unique positive IDs'),
    z
      .strictObject({
        kind: z.literal('text'),
        text: drawingText,
      })
      .describe('Edit a single plain text run inside a Word drawing text box'),
  ]),
})

export type DrawingChange = z.input<typeof DrawingInput>['change']

const invalid = () =>
  refuse(
    'invalid',
    'Use distinct IDs and ports on different shapes. Keep the drawing within the paragraph column and page.',
  )
export const drawing = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'drawing',
  says: 'Create a canvas at a paragraph or replace the shapes, text and linked connector ports of an existing canvas. Edit plain text in a Word text box. Inspect the drawing with object at picture 1.',
  refuses: ['invalid', 'deleted', 'changed_since', 'not_allowed', 'unsupported'],
  input: DrawingInput,
  resolve: (doc, { at, change }, context) => {
    if (change.kind === 'create') {
      const place = paragraphAt(doc, at)
      if (isRefusal(place)) return place
      if (place.spot.drawing !== undefined) return refuse('invalid', 'Anchor a drawing to a paragraph')
      const frame = canvasFrame(change.canvas, roomAt(doc, place.id))
      if (!frame) return invalid()
      const offset = offsetAt(doc, place, {})
      if (isRefusal(offset)) return offset
      const making = new Making(doc, context, doc.storyOf(place.id)?.path)
      return making.steps(insteadOf(doc, [putAt(place.element, offset, [canvasRun(frame, making.number())])]))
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
      return refuse('not_allowed', 'This drawing is locked or hidden')
    const frame = change.kind === 'replace' ? canvasFrame(change.canvas, roomAt(doc, target.id)) : undefined
    if (change.kind === 'replace' && !frame) return invalid()
    const next =
      change.kind === 'text'
        ? changeBoxWords(target.drawing, change.text)
        : frame === undefined
          ? undefined
          : changedCanvas(target.drawing, frame)
    if (!next) return refuse('unsupported', 'Choose an editable canvas or a plain Word text box with one run')
    const paragraph = withoutOldCopy(
      changedDrawing(target.element, target.number, () => next),
      target.number,
    )
    return new Making(doc, context).steps(insteadOf(doc, [paragraph]))
  },
  example: {
    at: 'paragraph 1',
    change: {
      kind: 'create',
      canvas: {
        nodes: [
          {
            id: 1,
            kind: 'textBox',
            box: { x: 6, y: 6, width: 108, height: 42 },
            text: 'Summary',
            fill: 'E2F0FA',
            stroke: '336699',
          },
        ],
        connectors: [],
      },
    },
  },
})
