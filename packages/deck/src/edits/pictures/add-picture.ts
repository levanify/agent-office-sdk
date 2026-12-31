import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { pictureMedia, pictureUploads } from '../../model/picture-media.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { surroundings } from '../../model/inherit.ts'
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

const size = Schema.optional(
  Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.1), Schema.isLessThanOrEqualTo(100_000)),
)
export const addPicture = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'addPicture',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Add an uploaded PNG, JPEG, GIF or BMP to a slide or empty placeholder.',
  input: taking({
    at: At.annotate({ description: 'A slide, or an empty box on it such as "Slide 2/Picture Placeholder 3"' }),
    ...pictureUploads.fields,
    description: Schema.String.check(Schema.isMaxLength(10_000)).annotate({
      description: 'What it shows, for people who cannot see it',
    }),
    position: Schema.optional(
      taking({ x: Schema.Finite, y: Schema.Finite, width: size, height: size }).annotate({
        description: 'In points. With one size the other follows. Left out means the middle of the slide',
      }),
    ),
    name: Schema.optional(ShapeName),
  }),
  resolve: (deck, input, context) => {
    const picture = pictureMedia(deck, context, input),
      slide = slideAt(deck, input.at)
    if (isRefusal(slide)) return slide
    if (isRefusal(picture)) return picture
    const tree = deck.tree(slide.path),
      id = newShapeId(context)
    if (input.at.includes('/') || input.at.startsWith('s_')) {
      const place = shapeAtAddress(deck, input.at),
        around = surroundings(deck, slide.path)
      if (isRefusal(place)) return place
      const ph = placeholderOf(place.shape.element),
        frame = around === undefined ? undefined : ownPosition(around, place.shape.element)
      if (
        ph === undefined ||
        place.shape.element.name !== 'p:sp' ||
        bodyText(textBodyOf(place.shape.element)) !== '' ||
        frame === undefined
      )
        return refuse('invalid', `"${place.shape.name}" is not an empty box of the layout. Name the slide instead`)
      const fitted = intoBox(picture, frame, ph.attributes['type'] === 'pic'),
        made = newPicture(
          {
            id: place.shape.id,
            number: Number(numberOfShape(place.shape.element)),
            name: place.shape.name,
            description: input.description,
            position: plain(fitted.frame),
          },
          withCrop(stretchedPicture('p:blipFill', picture.path, picture.svg), fitted.crop),
        )
      return changes(deck, [
        ...picture.changes,
        pieceChange(slide.id, place.shape.id, 'all', withPlaceholder(made, ph)),
      ])
    }
    const { width, height } = deck.size,
      shrink = Math.min(1, width / picture.width, height / picture.height),
      given = input.position
    const across =
        given?.width ??
        (given?.height === undefined ? picture.width * shrink : (picture.width * given.height) / picture.height),
      down =
        given?.height ??
        (given?.width === undefined ? picture.height * shrink : (picture.height * given.width) / picture.width)
    const shape = newPicture(
      {
        id,
        number: numberFor(id, tree),
        name: input.name ?? freeName(tree, 'Picture'),
        description: input.description,
        position: plain({
          x: given?.x ?? (width - across) / 2,
          y: given?.y ?? (height - down) / 2,
          width: across,
          height: down,
        }),
      },
      stretchedPicture('p:blipFill', picture.path, picture.svg),
    )
    return changes(deck, [
      ...picture.changes,
      { kind: 'addShape', slide: slide.id, after: topOf(tree), xml: keptXml(shape) },
    ])
  },
  example: { at: 'Slide 1', upload: 'u_logo', description: 'The company logo', position: { x: 60, y: 60, width: 120 } },
})
