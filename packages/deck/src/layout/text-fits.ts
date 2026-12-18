import { ParagraphCache, type FontBook } from '@office/draw'
import { child, type Element } from '@office/ooxml'
import type { DeckReader } from '../model/deck.ts'
import { surroundings } from '../model/inherit.ts'
import { ownPosition } from '../model/moving.ts'
import { onSlide, transformOf, withinGroups } from '../model/position.ts'
import { changedText, type TextFit } from '../model/read-body.ts'
import { everyShape } from '../model/shape-tree.ts'
import { drawPage } from './draw-page.ts'
import { hasWords } from './shape-text.ts'

const wasChanged = (shape: Element): boolean => [child(child(shape, 'p:txBody'), 'a:bodyPr'), transformOf(shape)].some((e) => e?.attributes[changedText] === '1')
export function textFits(deck: DeckReader, fonts: FontBook): readonly TextFit[] {
  const cache = new ParagraphCache(fonts)
  return deck.slides.flatMap((slide): readonly TextFit[] => {
    const changed = everyShape(deck.tree(slide.path)).filter((s) => wasChanged(s.element)), around = surroundings(deck, slide.path)
    const drawn = changed.length === 0 || around === undefined ? [] : drawPage(deck, slide, cache)?.shapes ?? []
    return changed.flatMap((s): readonly TextFit[] => {
      const now = drawn.find((d) => d.id === s.id), text = now?.text, own = around === undefined ? undefined : ownPosition(around, s.element)
      if (now === undefined || text === undefined || own === undefined || !hasWords(text.paragraphs)) return []
      const { fit, scale } = text.settings, before = onSlide(own, s.groups), at = { slide: slide.id, shape: s.id, scale: text.scale }
      if (fit === 'shrink') return Math.abs(scale.font - text.scale.font) < 0.001 && Math.abs(scale.spacing - text.scale.spacing) < 0.001 ? [] : [at]
      return fit === 'grow' && Math.abs(before.height - now.position.height) > 0.05 ? [{ ...at, position: withinGroups(now.position, s.groups) }] : []
    })
  })
}
