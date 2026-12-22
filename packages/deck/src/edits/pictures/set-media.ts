import { z } from 'zod'
import { defineEdit, refuse } from '@office/core'
import { element } from '@office/ooxml'
import { findPlace } from '../../model/address.ts'
import { buildTree, timelineOn } from '../../model/builds.ts'
import { placeMedia } from '../../model/carry.ts'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { fromBase64 } from '../../model/encoding.ts'
import { audioPoster, audioTrack, validClip, wholeTrack, type Clip } from '../../model/media.ts'
import { newPicture } from '../../model/new-shape.ts'
import { keptXml } from '../../model/parts.ts'
import { stretchedPicture } from '../../model/picture.ts'
import { ShapeName, PlaceInput } from '../../model/place-input.ts'
import { plain } from '../../model/position.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { freeName, numberFor, numberOfShape, topOf } from '../../model/shape-tree.ts'
import { At, changes, newShapeId } from '../../model/targets.ts'
import { waveDuration } from '../../model/wave.ts'
import { asChanges } from '../undo/put-back.ts'
const speaker =
  'iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAABeUlEQVR4nO2UUQoDIQxEc5AeqgfsXaf4sUspdmt0EhPXgQeCUjrPrPJ4vm7NuXAAStILAJk0AmBMWAFwJowATGaaAATDVQCC4iIAwTEVgCSYCEAyqAKQFIoAJGdIABahSwAWYwvQCEAUjlhJCC3gO14CQpa3knAuPnApN1HCpQBE+6atp8BVQG8Jyyn4FIDZD1rLHnsKXAS03KB2nzUF5gJ+ZWRC0gi4CmNKamd6BUADI6PvBGsKQguonVtaQO23t4AtYAsILmAL2AK2gC2AJKCWWwvoPdMjoAA2V2Hcfu2MAjEX8OtP9442sbyfANa3Tb59XwHaG3a4/aoA8ZTAniAlMkXAv1t2Kn8poABrWku0PqC95acJmFi+SUBYCezy4QX0vBksAQUshmwBSgEFrFy+RUABq5ZvFVBAUoQlIKMEYQvIJEGsBGSQINYCIksQLwEFBEO8BRxgMjICQ8AsEcKgpZgWGCNMRor+A2TEAksB30CJeHAu7sobr1rxYn+28J8AAAAASUVORK5CYII='
const ms = z.int().nonnegative()
const input = z.strictObject({
  at: At,
  upload: z.string().min(1).optional(),
  name: ShapeName.optional(),
  position: PlaceInput.optional(),
  playback: z.enum(['click', 'automatic']).optional(),
  startMs: ms.optional(),
  endMs: ms.optional(),
  fadeInMs: ms.optional(),
  fadeOutMs: ms.optional(),
  bookmarks: z
    .array(z.strictObject({ name: ShapeName, atMs: ms }))
    .max(256)
    .optional(),
})
function revised(original: Clip, update: z.infer<typeof input>): Clip {
  return {
    ...original,
    startMs: update.startMs ?? original.startMs,
    endMs: update.endMs ?? original.endMs,
    fadeInMs: update.fadeInMs ?? original.fadeInMs,
    fadeOutMs: update.fadeOutMs ?? original.fadeOutMs,
    bookmarks: update.bookmarks ?? original.bookmarks,
    playback: update.playback ?? original.playback,
  }
}
export const setMedia = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setMedia',
  role: 'editor',
  refuses: ['deleted', 'unsupported'],
  says: 'Add uploaded PCM WAV audio to a slide or change its playback by shape address. Times are absolute milliseconds, end exclusive.',
  input,
  resolve: (deck, edit, context) => {
    const place = findPlace(deck, edit.at)
    if (place === undefined || place.notes === true || place.cell !== undefined || place.mark !== undefined)
      return refuse('invalid', 'Choose a slide to add audio or a media shape to edit')
    const { slide, shape } = place,
      tree = deck.tree(slide.path),
      timeline = timelineOn(tree)
    if (timeline === undefined)
      return refuse('unsupported', 'Keep this imported timeline intact. Choose a slide with supported timing')
    const made: DeckChange[] = []
    let number: string, clip: Clip
    if (shape === undefined) {
      if (edit.upload === undefined) return refuse('invalid', 'Upload a PCM WAV file first')
      const bytes = context.upload(edit.upload)
      if (bytes === undefined)
        return refuse('invalid', 'This upload is unavailable. Upload the audio to this deck first')
      const duration = waveDuration(bytes)
      if (duration === undefined)
        return refuse('invalid', 'Choose a mono or stereo PCM WAV file of up to 50 MB with 8 or 16 bit samples')
      const position = edit.position ?? plain({ x: 24, y: deck.size.height - 72, width: 48, height: 48 })
      if (position.width <= 0 || position.height <= 0) return refuse('invalid', 'Choose a visible media frame')
      clip = revised(wholeTrack(duration), edit)
      const id = newShapeId(context),
        native = numberFor(id, tree)
      number = String(native)
      const track = placeMedia(deck, bytes, clip.format, 'wav'),
        poster = placeMedia(deck, fromBase64(speaker), 'image/png', 'png')
      const picture = newPicture(
        { id, number: native, name: edit.name ?? freeName(tree, 'Audio'), description: 'Audio', position },
        stretchedPicture('p:blipFill', poster.path),
      )
      made.push(...track.changes, ...poster.changes, {
        kind: 'addShape',
        slide: slide.id,
        after: topOf(tree),
        xml: keptXml(audioPoster(picture, track.path, clip)),
      })
    } else {
      if (edit.upload !== undefined || edit.name !== undefined || edit.position !== undefined)
        return refuse('invalid', 'Use a slide address to insert audio')
      const original = audioTrack(deck, shape.element, timeline.media)
      if (original === undefined) return refuse('unsupported', 'Select a supported audio clip')
      number = numberOfShape(shape.element)
      clip = revised(original.clip, edit)
      made.push(pieceChange(slide.id, shape.id, 'all', original.replace(clip)))
    }
    if (!validClip(clip))
      return refuse('invalid', 'Keep fades and uniquely named bookmarks within the clip, before its end')
    const next = { number, playback: clip.playback, durationMs: clip.endMs - clip.startMs }
    const tracks =
      shape === undefined ? [...timeline.media, next] : timeline.media.map((t) => (t.number === number ? next : t))
    const timing = buildTree(timeline.steps, timeline.paths, tracks)
    return changes(deck, [
      ...made,
      { kind: 'slidePiece', piece: 'timing', slide: slide.id, xml: keptXml(element('piece', {}, [timing])) },
    ])
  },
  example: { at: 'Slide 1', upload: 'u_audio', name: 'Voice', startMs: 200, endMs: 1600 },
})
