import { MorphMatch, pairShapes } from '../../model/pair-shapes.ts'
import { timedPiece } from '../../model/transition.ts'
import { z } from 'zod'
import { defineEdit, isRefusal, refuse, UserText } from '@office/core'
import { element } from '@office/ooxml'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { layoutNamed } from '../../model/inherit.ts'
import { ontoLayout } from '../../model/new-slide.ts'
import { keptXml } from '../../model/parts.ts'
import { kindOfRelation, relationTypes } from '../../model/relations.ts'
import { sectionChanges } from '../../model/sections.ts'
import { shapeChanges } from '../../model/shape-changes.ts'
import { At, changes, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const setSlide = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setSlide',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Set layout, visibility, section, transition or advance time.',
  input: z.strictObject({
    slide: At,
    advanceMs: z
      .int()
      .min(100)
      .max(86_400_000)
      .nullable()
      .optional()
      .describe('Milliseconds before advancing. null restores manual advance'),
    matches: z
      .array(MorphMatch)
      .min(1)
      .max(256)
      .optional()
      .describe('With morph, pair existing objects by renaming both'),
    transitionSpeed: z.enum(['slow', 'med', 'fast']).optional(),
    transition: z.enum(['none', 'fade', 'push', 'wipe', 'morph']).optional(),
    layout: z.string().min(1).max(500).optional(),
    hidden: z.boolean().optional(),
    section: z
      .string()
      .max(200)
      .nullable()
      .optional()
      .describe('The name of the section that begins here. null joins it to the one before'),
  }),
  resolve: (deck, input, context) => {
    const slide = slideAt(deck, input.slide)
    if (isRefusal(slide)) return slide
    const list: DeckChange[] = [],
      tree = deck.tree(slide.path)
    if (input.matches !== undefined) {
      if (input.transition !== 'morph' || input.layout !== undefined)
        return refuse('invalid', 'Use matches with morph and keep the layout')
      const paired = pairShapes(deck, slide, input.matches)
      if (isRefusal(paired)) return paired
      list.push(...paired)
    }
    if (input.layout !== undefined) {
      const layout = layoutNamed(deck, input.layout),
        relation = deck.part(slide.path)?.relations.find((r) => kindOfRelation(r.type) === 'slideLayout')
      if (isRefusal(layout)) return layout
      const next = deck.tree(layout.path)
      if (tree === undefined || next === undefined || relation === undefined)
        return refuse('invalid', 'That slide has no layout')
      list.push(
        {
          kind: 'relate',
          path: slide.path,
          relation: UserText.parse(relation.id),
          type: UserText.parse(relationTypes.layout),
          target: UserText.parse(layout.path),
        },
        ...shapeChanges(slide.id, tree, ontoLayout(tree, deck.tree(relation.target), next, context)),
      )
    }
    if (input.advanceMs !== undefined || input.transition !== undefined || input.transitionSpeed !== undefined) {
      if (tree === undefined) return refuse('deleted', 'That slide is missing')
      list.push({
        kind: 'slidePiece',
        slide: slide.id,
        piece: 'transition',
        xml: keptXml(timedPiece(tree, input.advanceMs, input.transition, input.transitionSpeed)),
      })
    }
    if (input.hidden !== undefined)
      list.push({
        kind: 'slidePiece',
        slide: slide.id,
        piece: 'shown',
        xml: keptXml(element('piece', { show: input.hidden ? '0' : undefined })),
      })
    if (input.section !== undefined) {
      const sections = sectionChanges(deck, slide, input.section, context)
      if (isRefusal(sections)) return sections
      list.push(...sections)
    }
    return list.length === 0
      ? refuse('invalid', 'Say what should change: layout, hidden, transition, advanceMs or section')
      : changes(deck, list)
  },
  example: { slide: 'Slide 1', hidden: true, section: 'Appendix' },
})
