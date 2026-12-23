import { z } from 'zod'
import { defineEdit, isRefusal, refuse, type Context } from '@office/core'
import { uploadedPicture, withoutMetadata } from '@office/draw'
import { findPlace } from '../../model/address.ts'
import { placeMedia } from '../../model/carry.ts'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { embeddedObject, objectFile, objectGraphic, placeFile, withGraphic } from '../../model/embedded-object.ts'
import { fromBase64 } from '../../model/encoding.ts'
import { surroundings } from '../../model/inherit.ts'
import { ownPosition } from '../../model/moving.ts'
import { newObjectFrame, objectPreview } from '../../model/new-object.ts'
import { objectIcon } from '../../model/object-icon.data.ts'
import { keptXml } from '../../model/parts.ts'
import { PlaceInput, ShapeName } from '../../model/place-input.ts'
import { plain, type ShapePosition } from '../../model/position.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { freeName, numberFor, topOf } from '../../model/shape-tree.ts'
import { At, changes, newShapeId } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const iconSide = 64,
  largest = 50 * 1024 * 1024
const Upload = z.string().min(1).max(200)

function shown(deck: DeckReader, preview: string | undefined, context: Context) {
  if (preview === undefined) return { ...placeMedia(deck, fromBase64(objectIcon), 'image/png', 'png'), size: undefined }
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
  picture: { readonly across: number; readonly down: number } | undefined,
): ShapePosition {
  const share = picture === undefined ? 1 : Math.min(size.width / 2 / picture.across, size.height / 2 / picture.down),
    width = picture === undefined ? iconSide : picture.across * share,
    height = picture === undefined ? iconSide : picture.down * share
  return plain({ x: (size.width - width) / 2, y: (size.height - height) / 2, width, height })
}
export const setObject = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setObject',
  role: 'editor',
  refuses: ['deleted', 'unsupported'],
  says: 'Embed an uploaded DOCX, XLSX or PPTX on a slide, or replace the file or preview picture of an embedded object',
  input: z.strictObject({
    at: At,
    upload: Upload.optional(),
    preview: Upload.optional().describe('A picture upload. An icon is shown without one'),
    name: ShapeName.optional(),
    position: PlaceInput.optional(),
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
    const picture = shown(deck, edit.preview, context)
    if (isRefusal(picture)) return picture
    const icon = picture.size === undefined,
      side = icon ? iconSide : undefined
    if (shape === undefined) {
      if (given === undefined) return refuse('invalid', 'Upload the file to embed first')
      const position = edit.position ?? frameFor(deck, picture.size)
      if (position.width <= 0 || position.height <= 0) return refuse('invalid', 'Choose a visible frame')
      const id = newShapeId(context),
        name = edit.name ?? freeName(around.slide, 'Object'),
        start = { id, number: numberFor(id, around.slide), name, description: 'Embedded file', position }
      const graphic = objectGraphic(
        { file: given.file, path: given.path, picture: objectPreview(picture.path, position, side), icon },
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
    const graphic = objectGraphic(
      { file: kept.file, path: kept.path, picture: objectPreview(picture.path, position, side), icon },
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
