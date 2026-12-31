import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse, type Context } from '@office/core'
import { uploadedPicture, withoutMetadata } from '@office/draw'
import { findPlace } from '../../model/address.ts'
import { placeMedia } from '../../model/carry.ts'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import {
  embeddedObject,
  objectFile,
  objectGraphic,
  placeFile,
  withGraphic,
  type ObjectFile,
} from '../../model/embedded-object.ts'
import { surroundings, type Surroundings } from '../../model/inherit.ts'
import { ownPosition } from '../../model/moving.ts'
import { newObjectFrame, objectPreview } from '../../model/new-object.ts'
import { cardSize, objectCard } from '../../model/object-card.ts'
import { keptXml } from '../../model/parts.ts'
import { PlaceInput, ShapeName } from '../../model/place-input.ts'
import { plain, type ShapePosition } from '../../model/position.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { aboutShape, freeName, numberFor, shapeElements, topOf, treeRoot } from '../../model/shape-tree.ts'
import { At, changes, newShapeId } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const aside = 14,
  largest = 50 * 1024 * 1024
const Upload = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))

const cardOf = (deck: DeckReader, name: string, { kind }: ObjectFile) =>
  placeMedia(deck, objectCard(name, kind), 'image/x-emf')
function pictureOf(deck: DeckReader, preview: string, context: Context) {
  const picture = uploadedPicture(context, preview)
  if (isRefusal(picture)) return picture
  if (withoutMetadata(picture.bytes) === undefined)
    return refuse('invalid', 'Choose a valid PNG, JPEG or GIF preview for viewer copies')
  return { ...placeMedia(deck, picture.bytes, picture.type), size: picture }
}
function givenFile(deck: DeckReader, upload: string, context: Context) {
  const bytes = context.upload(upload)
  if (bytes === undefined) return refuse('invalid', 'This upload is unavailable. Upload the file to this deck first')
  if (bytes.length > largest) return refuse('invalid', 'Choose a file of up to 50 MB')
  const file = objectFile(bytes)
  return file === undefined
    ? refuse('unsupported', 'Choose a Word, Excel or PowerPoint file (DOCX, XLSX or PPTX) without macros or a password')
    : { file, ...placeFile(deck, bytes, file) }
}
function frameFor(
  { size }: DeckReader,
  around: Surroundings,
  picture: { readonly across: number; readonly down: number } | undefined,
): ShapePosition {
  const share = picture === undefined ? 1 : Math.min(size.width / 2 / picture.across, size.height / 2 / picture.down),
    across = picture === undefined ? cardSize.width : picture.across * share,
    down = picture === undefined ? cardSize.height : picture.down * share,
    width = Math.min(across, size.width),
    height = Math.min(down, size.height),
    right = size.width - width,
    bottom = size.height - height
  const others = shapeElements(treeRoot(around.slide)).flatMap((e) => ownPosition(around, e) ?? []),
    places = Array.from({ length: others.length + 1 }, (_, i) => ({
      x: right === 0 ? 0 : (right / 2 + i * aside) % right,
      y: bottom === 0 ? 0 : (bottom / 2 + i * aside) % bottom,
    }))
  const free = places.find(({ x, y }) => !others.some((o) => Math.abs(o.x - x) < 1 && Math.abs(o.y - y) < 1))
  return plain({ ...(free ?? { x: right / 2, y: bottom / 2 }), width, height })
}
export const setObject = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setObject',
  role: 'editor',
  refuses: ['deleted', 'unsupported'],
  says: 'Embed an uploaded DOCX, XLSX or PPTX on a slide, or replace the file or preview picture of an embedded object',
  input: taking({
    at: At,
    upload: Schema.optional(Upload),
    preview: Schema.optional(Upload).annotate({ description: 'A picture upload. An icon is shown without one' }),
    name: Schema.optional(ShapeName),
    position: Schema.optional(PlaceInput),
  }),
  resolve: (deck, edit, context) => {
    const place = findPlace(deck, edit.at)
    if (place === undefined || place.notes === true || place.cell !== undefined || place.mark !== undefined)
      return refuse('invalid', 'Choose a slide to embed a file, or an embedded object to change')
    const { slide, shape } = place,
      around = surroundings(deck, slide.path)
    if (around === undefined) return refuse('deleted', 'That slide is not there any more')
    const given = edit.upload === undefined ? undefined : givenFile(deck, edit.upload, context)
    if (given !== undefined && isRefusal(given)) return given
    const preview = edit.preview === undefined ? undefined : pictureOf(deck, edit.preview, context)
    if (preview !== undefined && isRefusal(preview)) return preview
    const icon = preview === undefined,
      card = icon ? cardSize : undefined
    if (shape === undefined) {
      if (given === undefined) return refuse('invalid', 'Upload the file to embed first')
      const position = edit.position ?? frameFor(deck, around, preview?.size)
      if (position.width <= 0 || position.height <= 0) return refuse('invalid', 'Choose a visible frame')
      const id = newShapeId(context),
        name = edit.name ?? freeName(around.slide, 'Object'),
        picture = preview ?? cardOf(deck, name, given.file),
        start = { id, number: numberFor(id, around.slide), name, description: 'Embedded file', position }
      const graphic = objectGraphic(
        { file: given.file, path: given.path, picture: objectPreview(picture.path, position, card), icon },
        position,
      )
      return changes(deck, [
        ...given.changes,
        ...picture.changes,
        { kind: 'addShape', slide: slide.id, after: topOf(around.slide), xml: keptXml(newObjectFrame(start, graphic)) },
      ])
    }
    if (edit.name !== undefined || edit.position !== undefined)
      return refuse('invalid', 'Rename or move an object with the edits for shapes')
    const now = embeddedObject(deck, shape.element),
      position = ownPosition(around, shape.element)
    if (now === undefined || position === undefined || shape.element.name !== 'p:graphicFrame')
      return refuse('unsupported', 'That is not an embedded object')
    if (now.linked)
      return refuse('unsupported', 'That object is a link to a file. Only an embedded file can change here')
    if (given === undefined && edit.preview === undefined)
      return refuse('invalid', 'Upload a new file, a new preview or both')
    const kept = given ?? now
    if (kept.file === undefined || kept.path === undefined)
      return refuse('unsupported', 'Replace the older file of this object together with its preview')
    const picture = preview ?? cardOf(deck, aboutShape(shape.element)?.attributes['name'] ?? '', kept.file),
      graphic = objectGraphic(
        { file: kept.file, path: kept.path, picture: objectPreview(picture.path, position, card), icon },
        position,
      )
    const made: readonly DeckChange[] = [
      ...(given?.changes ?? []),
      ...picture.changes,
      pieceChange(slide.id, shape.id, 'all', withGraphic(shape.element, graphic)),
    ]
    return changes(deck, made)
  },
  example: { at: 'Slide 1', upload: 'u_workbook', name: 'Budget' },
})
