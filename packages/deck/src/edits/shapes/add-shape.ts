import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Timeline } from '@office/draw'
import { child } from '@office/ooxml'
import { ConnectorPorts, connectLine } from '../../model/connector-ports.ts'
import { anchorOf } from '../../model/address.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { newLine, newPresetShape, newTextBox } from '../../model/new-shape.ts'
import { withBody } from '../../model/new-slide.ts'
import { keptXml } from '../../model/parts.ts'
import { PlaceInput, ShapeName } from '../../model/place-input.ts'
import { presetNames } from '../../model/preset-names.data.ts'
import { LookInput, withWholeLook } from '../../model/shape-look.ts'
import { freeName, numberFor, topOf } from '../../model/shape-tree.ts'
import { ParagraphStyleInput, TextStyleInput, withParagraphStyle, withTextStyle } from '../../model/style-input.ts'
import { At, changes, newShapeId, slideAt } from '../../model/targets.ts'
import { bodyText, changeParagraphs, changeRuns, replaceWhole } from '../../model/text-body.ts'
import { timelineGroup } from '../../model/timeline.ts'
import { saidWords, Words } from '../../model/words.ts'
import { asChanges } from '../undo/put-back.ts'

const lines: readonly string[] = [
  'line',
  'lineInv',
  'straightConnector1',
  'bentConnector2',
  'bentConnector3',
  'bentConnector4',
  'bentConnector5',
  'curvedConnector2',
  'curvedConnector3',
  'curvedConnector4',
  'curvedConnector5',
]
const names: ReadonlyMap<string, string> = new Map([
  ['text', 'TextBox'],
  ['rect', 'Rectangle'],
  ['roundRect', 'Rectangle: Rounded Corners'],
  ['ellipse', 'Oval'],
  ['rightArrow', 'Arrow: Right'],
  ['chevron', 'Arrow: Chevron'],
])
export const addShape = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'addShape',
  role: 'editor',
  refuses: ['deleted', 'invalid'],
  says: 'Add text, shape, timeline or line with optional connections.',
  input: taking({
    slide: At,
    kind: Schema.Union([Schema.Literal('text'), Schema.Literal('timeline'), Schema.Literals(presetNames)]).annotate({
      description:
        '"timeline" with a timeline schedule, "text" for a plain text box, or one of Office\'s shapes, such as rect, roundRect, ellipse, rightArrow, line',
    }),
    position: PlaceInput,
    connectorPorts: Schema.optional(ConnectorPorts),
    text: Schema.optional(Words),
    timeline: Schema.optional(Timeline),
    look: Schema.optional(LookInput),
    textStyle: Schema.optional(TextStyleInput),
    paragraphStyle: Schema.optional(ParagraphStyleInput),
    name: Schema.optional(ShapeName),
  }),
  resolve: (deck, input, context) => {
    const slide = slideAt(deck, input.slide)
    if (isRefusal(slide)) return slide
    const tree = deck.tree(slide.path)
    const ports = input.connectorPorts
    if (ports !== undefined && (!lines.includes(input.kind) || ports.start === null || ports.end === null))
      return refuse('invalid', 'New connections require a line and a target site')
    if (input.kind === 'timeline') {
      if (
        input.timeline === undefined ||
        input.text !== undefined ||
        input.look !== undefined ||
        input.textStyle !== undefined ||
        input.paragraphStyle !== undefined
      )
        return refuse('invalid', 'Supply a timeline schedule without extra shape text or styles')
      const group = timelineGroup(
        tree,
        context,
        input.name ?? freeName(tree, 'Timeline'),
        input.position,
        input.timeline,
      )
      if (isRefusal(group)) return group
      return changes(deck, [{ kind: 'addShape', slide: slide.id, after: topOf(tree), xml: keptXml(group) }])
    }
    if (input.timeline !== undefined) return refuse('invalid', 'Use kind timeline for a schedule')
    const id = newShapeId(context),
      isLine = lines.includes(input.kind)
    if (isLine && input.look?.textBox !== undefined) return refuse('invalid', 'A connector has no text box')
    const start = {
      id,
      number: numberFor(id, tree),
      name: input.name ?? freeName(tree, isLine ? 'Straight Connector' : (names.get(input.kind) ?? 'Shape')),
      description: input.look?.description,
      position: input.position,
    }
    const made =
      input.kind === 'text'
        ? newTextBox(start)
        : isLine
          ? newLine(start, input.kind)
          : newPresetShape(start, input.kind)
    const tied = ports === undefined ? made : connectLine(deck, slide, made, input.position, [], ports)
    if (isRefusal(tied)) return tied
    const shape = input.look === undefined ? tied : withWholeLook(tied, input.look)
    const { textStyle, paragraphStyle } = input,
      words =
        input.text === undefined || child(shape, 'p:txBody') === undefined
          ? undefined
          : saidWords(input.text, anchorOf({ slide, shape: { id } }), context)
    if (isRefusal(words)) return words
    const full =
      child(shape, 'p:txBody') === undefined
        ? shape
        : withBody(shape, (body) => {
            const said = words === undefined ? body : replaceWhole(body, words.text),
              all = { from: 0, to: bodyText(said).length }
            const styled = textStyle === undefined ? said : changeRuns(said, all, (s) => withTextStyle(s, textStyle))
            const laid =
              paragraphStyle === undefined
                ? styled
                : changeParagraphs(styled, all, (s) => withParagraphStyle(s, paragraphStyle))
            return words?.finished(laid, 0) ?? laid
          })
    return changes(deck, [
      { kind: 'addShape', slide: slide.id, after: topOf(tree), xml: keptXml(full) },
      ...(words?.linked ?? []),
    ])
  },
  example: {
    slide: 'Slide 1',
    kind: 'rect',
    position: { x: 60, y: 120, width: 240, height: 80, rotation: 0, flipH: false, flipV: false },
    text: 'EBITDA up 18%',
    look: { fill: { theme: 'accent1', lighter: 0.8 }, line: 'none' },
    textStyle: { colour: { theme: 'dark1' }, size: 18 },
  },
})
