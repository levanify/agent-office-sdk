import { z } from 'zod'
import { defineEdit, isRefusal, refuse, UserText } from '@office/core'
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

const destination = z
  .string()
  .max(2_000)
  .regex(/^(?:slide\s+\d+|p_[a-z0-9]+)$/i)
  .describe('Slide 2 or its ID')
const navigation = z.union([
  z.strictObject({ slide: destination }),
  z.strictObject({ return: z.literal(true) }),
  z.strictObject({ sequence: z.array(destination).min(1).max(1000) }),
])
export const setNavigation = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setNavigation',
  role: 'editor',
  refuses: ['deleted'],
  says: 'On click or hover, go to a slide, return to the last slide viewed or play a sequence then come back. null clears the trigger',
  input: z.strictObject({ at: At, trigger: z.enum(['click', 'hover']), action: navigation.nullable() }),
  resolve: (deck, input) => {
    const place = shapeAtAddress(deck, input.at)
    if (isRefusal(place)) return place
    const { shape, slide, found } = place
    const properties = aboutShape(shape.element)
    if (
      found.cell !== undefined ||
      found.mark !== undefined ||
      shape.element.name === 'mc:AlternateContent' ||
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
        list.push({ kind: 'partXml', path: UserText.parse(deck.main), xml: keptXml(show.tree) })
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
