import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { element } from '@office/ooxml'
import { findPlace } from '../../model/address.ts'
import { buildTree, timelineOn } from '../../model/builds.ts'
import { placeMedia } from '../../model/carry.ts'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { fromBase64 } from '../../model/encoding.ts'
import { mediaPoster, mediaTrack, validClip, sourceOf, wholeTrack, type Clip } from '../../model/media.ts'
import { newPicture } from '../../model/new-shape.ts'
import { keptXml } from '../../model/parts.ts'
import { stretchedPicture } from '../../model/picture.ts'
import { ShapeName, PlaceInput } from '../../model/place-input.ts'
import { plain } from '../../model/position.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { freeName, numberFor, numberOfShape, topOf } from '../../model/shape-tree.ts'
import { At, changes, newShapeId } from '../../model/targets.ts'
import { uploadedPicture, withoutMetadata } from '@office/draw'
import { asChanges } from '../undo/put-back.ts'
const speaker =
  'iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAABeUlEQVR4nO2UUQoDIQxEc5AeqgfsXaf4sUspdmt0EhPXgQeCUjrPrPJ4vm7NuXAAStILAJk0AmBMWAFwJowATGaaAATDVQCC4iIAwTEVgCSYCEAyqAKQFIoAJGdIABahSwAWYwvQCEAUjlhJCC3gO14CQpa3knAuPnApN1HCpQBE+6atp8BVQG8Jyyn4FIDZD1rLHnsKXAS03KB2nzUF5gJ+ZWRC0gi4CmNKamd6BUADI6PvBGsKQguonVtaQO23t4AtYAsILmAL2AK2gC2AJKCWWwvoPdMjoAA2V2Hcfu2MAjEX8OtP9442sbyfANa3Tb59XwHaG3a4/aoA8ZTAniAlMkXAv1t2Kn8poABrWku0PqC95acJmFi+SUBYCezy4QX0vBksAQUshmwBSgEFrFy+RUABq5ZvFVBAUoQlIKMEYQvIJEGsBGSQINYCIksQLwEFBEO8BRxgMjICQ8AsEcKgpZgWGCNMRor+A2TEAksB30CJeHAu7sobr1rxYn+28J8AAAAASUVORK5CYII='
const ms = Schema.Natural
const input = taking({
  at: At,
  upload: Schema.optional(Schema.String.check(Schema.isMinLength(1))),
  poster: Schema.optional(Schema.String.check(Schema.isMinLength(1))),
  name: Schema.optional(ShapeName),
  position: Schema.optional(PlaceInput),
  playback: Schema.optional(Schema.Literals(['click', 'automatic'])),
  startMs: Schema.optional(ms),
  endMs: Schema.optional(ms),
  fadeInMs: Schema.optional(ms),
  fadeOutMs: Schema.optional(ms),
  bookmarks: Schema.optional(Schema.Array(taking({ name: ShapeName, atMs: ms })).check(Schema.isMaxLength(256))),
})
function revised(original: Clip, update: typeof input.Type): Clip {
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
  says: 'Add WAV or MP4 with a poster upload, or edit a clip. Times in ms, end excluded.',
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
      if (edit.upload === undefined) return refuse('invalid', 'Upload a WAV or MP4 file first')
      const bytes = context.upload(edit.upload)
      if (bytes === undefined)
        return refuse('invalid', 'This upload is unavailable. Upload the clip to this deck first')

      const cover = edit.poster === undefined ? undefined : uploadedPicture(context, edit.poster)
      if (cover !== undefined && isRefusal(cover)) return cover
      if (cover !== undefined && withoutMetadata(cover.bytes) === undefined)
        return refuse('invalid', 'Choose a valid PNG or JPEG poster for viewer copies')
      const source = sourceOf(bytes, cover?.type)
      if (source === undefined)
        return refuse('invalid', 'Use a PCM WAV or a local H.264 MP4 with an uploaded PNG or JPEG poster')
      const width =
        source.kind === 'video' ? Math.min(480, deck.size.width, (deck.size.height * source.width) / source.height) : 48
      const height = source.kind === 'video' ? (width * source.height) / source.width : 48
      const position =
        edit.position ??
        plain(
          source.kind === 'video'
            ? { x: (deck.size.width - width) / 2, y: (deck.size.height - height) / 2, width, height }
            : { x: 24, y: deck.size.height - 72, width, height },
        )
      if (position.width <= 0 || position.height <= 0) return refuse('invalid', 'Choose a visible media frame')
      clip = revised(wholeTrack(source), edit)
      const id = newShapeId(context),
        native = numberFor(id, tree)
      number = String(native)
      const track = placeMedia(deck, bytes, clip.format, clip.kind === 'audio' ? 'wav' : 'mp4'),
        poster =
          cover === undefined
            ? placeMedia(deck, fromBase64(speaker), 'image/png', 'png')
            : placeMedia(deck, cover.bytes, cover.type)
      const picture = newPicture(
        {
          id,
          number: native,
          name: edit.name ?? freeName(tree, clip.kind === 'audio' ? 'Audio' : 'Video'),
          description: clip.kind === 'audio' ? 'Audio' : 'Video',
          position,
        },
        stretchedPicture('p:blipFill', poster.path),
      )
      made.push(...track.changes, ...poster.changes, {
        kind: 'addShape',
        slide: slide.id,
        after: topOf(tree),
        xml: keptXml(mediaPoster(picture, track.path, clip)),
      })
    } else {
      if (
        edit.upload !== undefined ||
        edit.poster !== undefined ||
        edit.name !== undefined ||
        edit.position !== undefined
      )
        return refuse('invalid', 'Use a slide address to insert media')
      const original = mediaTrack(deck, shape.element, timeline.media)
      if (original === undefined) return refuse('unsupported', 'Select a supported media clip')
      number = numberOfShape(shape.element)
      clip = revised(original.clip, edit)
      made.push(pieceChange(slide.id, shape.id, 'all', original.replace(clip)))
    }
    if (!validClip(clip))
      return refuse('invalid', 'Keep fades and uniquely named bookmarks within the clip, before its end')
    const next = { kind: clip.kind, number, playback: clip.playback, durationMs: clip.endMs - clip.startMs }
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
