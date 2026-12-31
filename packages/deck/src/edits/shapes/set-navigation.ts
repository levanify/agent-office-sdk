import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse, UserText } from '@office/core'
import { element, mapElements, withChild, without, type Element } from '@office/ooxml'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { lastViewed, slideJump, withSequence } from '../../model/navigation.ts'
import { order } from '../../model/order.data.ts'
import { keptXml } from '../../model/parts.ts'
import { readPiece } from '../../model/pieces.ts'
import { referenceTo, relationTypes } from '../../model/relations.ts'
import { aboutShape } from '../../model/shape-tree.ts'
import { At, changes, shapeAtAddress, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const destination = Schema.String.check(
  Schema.isMaxLength(2_000),
  Schema.isPattern(/^(?:slide\s+\d+|p_[a-z0-9]+)$/i),
).annotate({ description: 'Slide 2 or its ID' })
const navigation = Schema.Union([
  taking({ slide: destination }),
  taking({ return: Schema.Literal(true) }),
  taking({ sequence: Schema.Array(destination).check(Schema.isMinLength(1), Schema.isMaxLength(1000)) }),
])
export const setNavigation = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setNavigation',
  role: 'editor',
  refuses: ['deleted'],
  says: 'On click or hover, jump, return to last slide or play a sequence and return. null clears.',
  input: taking({ at: At, trigger: Schema.Literals(['click', 'hover']), action: Schema.NullOr(navigation) }),
  resolve: (deck, input) => {
    const place = shapeAtAddress(deck, input.at)
    if (isRefusal(place)) return place
    const { shape, slide, found } = place
    const properties = aboutShape(shape.element)
    if (
      found.cell !== undefined ||
      found.mark !== undefined ||
      (shape.element.name === 'mc:AlternateContent' && shape.kind === 'kept') ||
      properties === undefined
    )
      return refuse('invalid', 'Choose a whole shape for a navigation action')
    const name = input.trigger === 'click' ? 'a:hlinkClick' : 'a:hlinkHover',
      { action } = input
    const list: DeckChange[] = []
    let next: Element | undefined
    if (action !== null) {
      if ('slide' in action) {
        const target = slideAt(deck, action.slide)
        if (isRefusal(target)) return target
        next = element(name, { 'r:id': referenceTo(relationTypes.slide, target.path), action: slideJump })
      } else if ('return' in action) next = element(name, { action: lastViewed })
      else {
        const tree = deck.tree(deck.main)
        if (tree === undefined) return refuse('invalid', 'The presentation is missing')
        const slides = []
        for (const address of action.sequence) {
          const target = slideAt(deck, address)
          if (isRefusal(target)) return target
          slides.push(target)
        }
        const show = withSequence(tree, slides)
        list.push({ kind: 'partXml', path: Schema.decodeUnknownSync(UserText)(deck.main), xml: keptXml(show.tree) })
        next = element(name, { action: show.action })
      }
    }
    const changed = mapElements(readPiece(shape.element, 'about'), (node) => {
      if (node !== properties) return node
      return next === undefined ? without(node, name) : withChild(node, next, order.about)
    })
    list.push({ kind: 'shapePiece', slide: slide.id, shape: shape.id, piece: 'about', xml: keptXml(changed) })
    return changes(deck, list)
  },
  example: { at: 'Slide 1/Title 1', trigger: 'click', action: { slide: 'Slide 2' } },
})
