import { namespaces } from './names.ts'
import {
  child,
  element,
  elementsOf,
  everyElement,
  mapElements,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import { readSlidePiece } from './pieces.ts'

export type Transition = 'morph' | 'fade' | 'push' | 'wipe' | 'none'
const lengths = { slow: 1000, med: 650, fast: 350 } as const
export const transitionLength = (speed: keyof typeof lengths = 'fast'): number => lengths[speed]
export interface SlideTiming {
  readonly advanceMs?: number | null
  readonly transition?: Transition
  readonly transitionSpeed?: 'slow' | 'med' | 'fast'
}
const morphNamespace = 'http://schemas.microsoft.com/office/powerpoint/2015/09/main'
function isObjectMorph(tree: Element, source: Element, action: Element | undefined): boolean {
  if (action?.attributes['option'] !== 'byObject' || !action.name.endsWith(':morph')) return false
  const prefix = action.name.slice(0, -6)
  const wrapper = elementsOf(tree).find(
    (e) => e.name === 'mc:AlternateContent' && elementsOf(e).some((branch) => branch.children.includes(source)),
  )
  const branch = wrapper === undefined ? undefined : elementsOf(wrapper).find((e) => e.children.includes(source))
  return (
    [action, source, branch, wrapper, tree]
      .map((e) => e?.attributes['xmlns:' + prefix])
      .find((value) => value !== undefined) === morphNamespace
  )
}
const ancillary = (e: Element): boolean => e.name === 'p:sndAc' || e.name === 'p:extLst'
export function timingOf(tree: Element | undefined): SlideTiming {
  if (tree === undefined) return {}
  const source = [...everyElement(readSlidePiece(tree, 'transition'))].find((e) => e.name === 'p:transition')
  if (source === undefined) return { transition: 'none' }
  const action = elementsOf(source).find((e) => !ancillary(e)),
    effect = action?.name
  const speed = source.attributes['spd']
  const ms = Number(source.attributes['advTm'])
  return {
    transitionSpeed: speed === 'slow' || speed === 'med' ? speed : 'fast',
    ...(Number.isSafeInteger(ms) && ms >= 100 && ms <= 86_400_000 ? { advanceMs: ms } : {}),
    ...(effect === undefined
      ? { transition: 'none' }
      : isObjectMorph(tree, source, action)
        ? { transition: 'morph' }
        : effect === 'p:fade'
          ? { transition: 'fade' }
          : effect === 'p:push'
            ? { transition: 'push' }
            : effect === 'p:wipe'
              ? { transition: 'wipe' }
              : {}),
  }
}
function morphChoice(before: Element): Element {
  const alternate = child(before, 'mc:AlternateContent')
  const old =
    child(before, 'p:transition') ?? child(child(alternate, 'mc:Fallback'), 'p:transition') ?? element('p:transition')
  const rest = elementsOf(old).filter(ancillary)
  const fallback = elementsOf(old).some((e) => !ancillary(e)) ? old : withChildren(old, [element('p:fade'), ...rest])
  const native = withChildren(old, [element('p159:morph', { option: 'byObject' }), ...rest])
  const choice = element('mc:Choice', { 'xmlns:p159': morphNamespace, Requires: 'p159' }, [native])
  const others =
    alternate === undefined
      ? []
      : elementsOf(alternate).filter((e) => e.name === 'mc:Choice' && e.attributes['Requires'] !== 'p159')
  const wrapper = element('mc:AlternateContent', { 'xmlns:mc': namespaces.mc, ...alternate?.attributes }, [
    choice,
    ...others,
    element('mc:Fallback', {}, [fallback]),
  ])
  return element('piece', {}, [wrapper])
}
export function timedPiece(
  tree: Element,
  advanceMs: number | null | undefined,
  transition: Transition | undefined,
  speed: SlideTiming['transitionSpeed'],
): Element {
  const piece = readSlidePiece(tree, 'transition')
  const before = elementsOf(piece).length === 0 ? element('piece', {}, [element('p:transition')]) : piece
  const writing = transition === 'morph' ? morphChoice(before) : before
  return mapElements(writing, (e) => {
    if (e.name !== 'p:transition') return e
    const next = withAttributes(e, {
      ...(advanceMs === undefined ? {} : { advTm: advanceMs ?? undefined }),
      ...(advanceMs === null ? { advClick: '1' } : {}),
      ...(speed === undefined ? {} : { spd: speed }),
    })
    if (transition === undefined || transition === 'morph') return next
    const effect = transition === 'none' ? [] : [element('p:' + transition, transition === 'fade' ? {} : { dir: 'l' })]
    return withChildren(next, [...effect, ...elementsOf(next).filter(ancillary)])
  })
}
