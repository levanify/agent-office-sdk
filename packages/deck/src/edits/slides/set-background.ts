import { z } from 'zod'
import { defineEdit, isRefusal } from '@office/core'
import { element } from '@office/ooxml'
import { placeMedia } from '../../model/carry.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { uploadedPicture } from '@office/draw'
import { keptXml } from '../../model/parts.ts'
import { stretchedPicture } from '../../model/picture.ts'
import { fillElement, InkInput } from '../../model/style-input.ts'
import { At, changes, slidesAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const setBackground = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setBackground',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Set colour, gradient or picture. null restores layout background.',
  input: z.strictObject({
    slides: z.array(At).min(1).max(1_000),
    background: z
      .union([z.strictObject({ upload: z.string().min(1).describe('The ID of an upload') }), InkInput])
      .nullable(),
  }),
  resolve: (deck, input, context) => {
    const slides = slidesAt(deck, input.slides),
      { background } = input
    if (isRefusal(slides)) return slides
    const picture =
      background !== null && typeof background === 'object' && 'upload' in background
        ? uploadedPicture(context, background.upload)
        : undefined
    if (isRefusal(picture)) return picture
    const media = picture === undefined ? undefined : placeMedia(deck, picture.bytes, picture.type)
    const fill =
      media !== undefined
        ? stretchedPicture('a:blipFill', media.path)
        : background === null || (typeof background === 'object' && 'upload' in background)
          ? undefined
          : fillElement(background)
    const xml = keptXml(
      element(
        'piece',
        {},
        fill === undefined ? [] : [element('p:bg', {}, [element('p:bgPr', {}, [fill, element('a:effectLst')])])],
      ),
    )
    return changes(deck, [
      ...(media?.changes ?? []),
      ...slides.map((s) => ({ kind: 'slidePiece', slide: s.id, piece: 'background', xml }) as const),
    ])
  },
  example: { slides: ['Slide 1'], background: { theme: 'light2' } },
})
