import { element, elementsOf, everyElement, mapElements, withAttributes, withChildren, type Element } from '@office/ooxml'
import { readSlidePiece } from './pieces.ts'

export type Transition = 'fade' | 'push' | 'wipe' | 'none'
export interface SlideTiming { readonly advanceMs?: number | null; readonly transition?: Transition; readonly transitionSpeed?: 'slow' | 'med' | 'fast' }
const ancillary = (e: Element): boolean => e.name === 'p:sndAc' || e.name === 'p:extLst'
export function timingOf(tree: Element | undefined): SlideTiming {
  if (tree === undefined) return {}
  const source = [...everyElement(readSlidePiece(tree, 'transition'))].find((e) => e.name === 'p:transition')
  if (source === undefined) return { transition: 'none' }
  const effect = elementsOf(source).find((e) => !ancillary(e))?.name
  const speed = source.attributes['spd']
  const ms = Number(source.attributes['advTm'])
  return {
    transitionSpeed: speed === 'slow' || speed === 'med' ? speed : 'fast',
    ...(Number.isSafeInteger(ms) && ms >= 100 && ms <= 86_400_000 ? { advanceMs: ms } : {}),
    ...(effect === undefined ? { transition: 'none' } : effect === 'p:fade' ? { transition: 'fade' } : effect === 'p:push' ? { transition: 'push' } : effect === 'p:wipe' ? { transition: 'wipe' } : {}),
  }
}
export function timedPiece(tree: Element, advanceMs: number | null | undefined, transition: Transition | undefined, speed: SlideTiming['transitionSpeed']): Element {
  const piece = readSlidePiece(tree, 'transition')
  const before = elementsOf(piece).length === 0 ? element('piece', {}, [element('p:transition')]) : piece
  return mapElements(before, (e) => {
    if (e.name !== 'p:transition') return e
    const next = withAttributes(e, {
      ...(advanceMs === undefined ? {} : { advTm: advanceMs ?? undefined }),
      ...(advanceMs === null ? { advClick: '1' } : {}),
      ...(speed === undefined ? {} : { spd: speed }),
    })
    if (transition === undefined) return next
    const effect = transition === 'none' ? [] : [element('p:' + transition, transition === 'fade' ? {} : { dir: 'l' })]
    return withChildren(next, [...effect, ...elementsOf(next).filter(ancillary)])
  })
}
