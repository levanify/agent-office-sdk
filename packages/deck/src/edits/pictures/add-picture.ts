import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { placeMedia } from '../../model/carry.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { surroundings } from '../../model/inherit.ts'
import { uploadedPicture } from '../../model/media.ts'
import { newPicture } from '../../model/new-shape.ts'
import { keptXml } from '../../model/parts.ts'
import { intoBox, stretchedPicture, withCrop, withPlaceholder } from '../../model/picture.ts'
import { ShapeName } from '../../model/place-input.ts'
import { plain } from '../../model/position.ts'
import { ownPosition } from '../../model/moving.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { freeName, numberFor, numberOfShape, topOf } from '../../model/shape-tree.ts'
import { placeholderOf, textBodyOf } from '../../model/shapes.ts'
import { At, changes, newShapeId, shapeAtAddress, slideAt } from '../../model/targets.ts'
import { bodyText } from '../../model/text-body.ts'
import { asChanges } from '../undo/put-back.ts'

const size = z.number().min(0.1).max(100_000).optional()
export const addPicture = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'addPicture', role: 'editor', refuses: ['deleted'], says: 'Adds an uploaded PNG, JPEG, GIF or BMP picture to a slide, or into an empty box of its layout',
  input: z.strictObject({
    at: At.describe('A slide, or an empty box on it such as "Slide 2/Picture Placeholder 3"'), upload: z.string().min(1).describe('The ID of an upload'), description: z.string().max(10_000).describe('What it shows, for people who cannot see it'),
    position: z.strictObject({ x: z.number(), y: z.number(), width: size, height: size }).optional().describe('In points. With one size the other follows. Left out means the middle of the slide'), name: ShapeName.optional(),
  }),
  resolve: (deck, input, context) => {
    const picture = uploadedPicture(context, input.upload), slide = slideAt(deck, input.at)
    if (isRefusal(slide)) return slide
    if (isRefusal(picture)) return picture
    const media = placeMedia(deck, picture.bytes, picture.type), tree = deck.tree(slide.path), id = newShapeId(context), natural = picture
    if (input.at.includes('/') || input.at.startsWith('s_')) {
      const place = shapeAtAddress(deck, input.at), around = surroundings(deck, slide.path)
      if (isRefusal(place)) return place
      const ph = placeholderOf(place.shape.element), frame = around === undefined ? undefined : ownPosition(around, place.shape.element)
      if (ph === undefined || place.shape.element.name !== 'p:sp' || bodyText(textBodyOf(place.shape.element)) !== '' || frame === undefined) return refuse('invalid', `"${place.shape.name}" is not an empty box of the layout. Name the slide instead`)
      const fitted = intoBox(natural, frame, ph.attributes['type'] === 'pic'), made = newPicture({ id: place.shape.id, number: Number(numberOfShape(place.shape.element)), name: place.shape.name, description: input.description, position: plain(fitted.frame) }, withCrop(stretchedPicture('p:blipFill', media.path), fitted.crop))
      return changes(deck, [...media.changes, pieceChange(slide.id, place.shape.id, 'all', withPlaceholder(made, ph))])
    }
    const { width, height } = deck.size, shrink = Math.min(1, width / natural.width, height / natural.height), given = input.position
    const across = given?.width ?? (given?.height === undefined ? natural.width * shrink : (natural.width * given.height) / natural.height), down = given?.height ?? (given?.width === undefined ? natural.height * shrink : (natural.height * given.width) / natural.width)
    const shape = newPicture({ id, number: numberFor(id, tree), name: input.name ?? freeName(tree, 'Picture'), description: input.description, position: plain({ x: given?.x ?? (width - across) / 2, y: given?.y ?? (height - down) / 2, width: across, height: down }) }, stretchedPicture('p:blipFill', media.path))
    return changes(deck, [...media.changes, { kind: 'addShape', slide: slide.id, after: topOf(tree), xml: keptXml(shape) }])
  },
  example: { at: 'Slide 1', upload: 'u_logo', description: 'The company logo', position: { x: 60, y: 60, width: 120 } },
})
