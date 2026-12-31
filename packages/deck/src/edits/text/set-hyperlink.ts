import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { mayOpen } from '@office/draw'
import { child, element, withChild, withChildren, without, isElement, type Element } from '@office/ooxml'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { order } from '../../model/order.data.ts'
import { keptXml } from '../../model/parts.ts'
import { readPiece } from '../../model/pieces.ts'
import { referenceTo, relationTypes } from '../../model/relations.ts'
import { At, bodyChange, changes, shapeAtAddress, slideAt, textAt } from '../../model/targets.ts'
import { changeRuns } from '../../model/text-body.ts'
import { stretchOf, TextPart } from '../../model/text-part.ts'
import { asChanges } from '../undo/put-back.ts'

export const setHyperlink = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setHyperlink',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Link text or shape to URL, email or slide. null unlinks.',
  input: taking({
    at: At,
    part: Schema.optional(TextPart),
    to: Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(4_000))).annotate({
      description: 'https://..., mailto:..., or a slide such as "Slide 4"',
    }),
    tip: Schema.optional(Schema.String.check(Schema.isMaxLength(255))),
    whole: Schema.optional(Schema.Boolean).annotate({ description: 'The shape itself, and not its text' }),
  }),
  resolve: (deck, input) => {
    const jump =
      input.to === null || mayOpen(input.to)
        ? undefined
        : /^(slide\s+\d+|p_\w+)$/i.test(input.to)
          ? slideAt(deck, input.to)
          : refuse(
              'invalid',
              'A link leads to a web page, an email address, a telephone number or a slide. Others could run something',
            )
    if (isRefusal(jump)) return jump
    const link = (name: string): Element | undefined =>
      input.to === null
        ? undefined
        : element(
            name,
            jump === undefined
              ? { 'r:id': referenceTo(relationTypes.hyperlink, input.to, true), tooltip: input.tip }
              : {
                  'r:id': referenceTo(relationTypes.slide, jump.path),
                  action: 'ppaction://hlinksldjump',
                  tooltip: input.tip,
                },
          )
    const shape = shapeAtAddress(deck, input.at)
    if (isRefusal(shape)) return shape
    if (input.whole === true || (shape.shape.element.name !== 'p:sp' && shape.found.cell === undefined)) {
      if (shape.shape.element.name === 'mc:AlternateContent')
        return refuse('invalid', 'This object is kept as it is and cannot carry a link')
      const about = readPiece(shape.shape.element, 'about'),
        next = link('a:hlinkClick')
      const changed = withChildren(
        about,
        about.children.map((c) =>
          !isElement(c)
            ? c
            : withChildren(
                c,
                c.children.map((d) =>
                  !isElement(d) || d.name !== 'p:cNvPr'
                    ? d
                    : next === undefined
                      ? without(d, 'a:hlinkClick')
                      : withChild(d, next, order.about),
                ),
              ),
        ),
      )
      const change: DeckChange = {
        kind: 'shapePiece',
        slide: shape.slide.id,
        shape: shape.shape.id,
        piece: 'about',
        xml: keptXml(changed),
      }
      return changes(deck, [change])
    }
    const place = textAt(deck, input.at)
    if (isRefusal(place)) return place
    const stretch = stretchOf(place.body, input.part, place.found.mark),
      next = link('a:hlinkClick')
    if (isRefusal(stretch)) return stretch
    if (stretch.from === stretch.to) return refuse('invalid', 'There is no text there to make into a link')
    return changes(deck, [
      bodyChange(
        place,
        changeRuns(place.body, stretch, (settings) =>
          next === undefined
            ? without(settings, 'a:hlinkClick')
            : withChild(
                child(settings, 'a:hlinkClick') === undefined ? settings : without(settings, 'a:hlinkClick'),
                next,
                order.runSettings,
              ),
        ),
      ),
    ])
  },
  example: { at: 'Slide 1/Title 1', to: 'https://example.com/report' },
})
