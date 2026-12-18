import { at, child, elementsOf, isElement, withChildren, type Element, type Node } from '@office/ooxml'

const acts: readonly string[] = ['p:set', 'p:anim', 'p:animClr', 'p:animEffect', 'p:animMotion', 'p:animRot', 'p:animScale', 'p:cmd', 'p:audio', 'p:video']
const holders: readonly string[] = ['p:par', 'p:seq', 'p:excl']
const aims = (e: Element, gone: ReadonlySet<string>): boolean => elementsOf(e).some((c) => (c.name === 'p:spTgt' && gone.has(c.attributes['spid'] ?? '')) || aims(c, gone))
const startsWithGone = (holder: Element, gone: ReadonlySet<string>): boolean => elementsOf(child(holder, 'p:cTn') ?? holder).some((c) => c.name === 'p:stCondLst' && aims(c, gone))

export function withoutShapes(timing: Element, gone: ReadonlySet<string>): Element | undefined {
  const prune = (e: Element): Element | undefined => {
    if (acts.includes(e.name)) return aims(e, gone) ? undefined : e
    if (holders.includes(e.name) && startsWithGone(e, gone)) return undefined
    const children = e.children.flatMap((c): readonly Node[] => { if (!isElement(c)) return [c]; const next = prune(c); return next === undefined ? [] : [next] })
    if (children.length === e.children.length && children.every((c, i) => c === e.children[i])) return e
    const next = withChildren(e, children)
    if (e.name === 'p:childTnLst') return elementsOf(next).length === 0 ? undefined : next
    if (e.name === 'p:cTn') return child(e, 'p:childTnLst') !== undefined && child(next, 'p:childTnLst') === undefined ? undefined : next
    if (holders.includes(e.name)) return child(next, 'p:cTn') === undefined ? undefined : next
    return next
  }
  const list = child(timing, 'p:tnLst'), kept = list === undefined ? undefined : prune(list), builds = child(timing, 'p:bldLst')
  if (kept === undefined || elementsOf(kept).length === 0) return undefined
  const left = builds === undefined ? [] : elementsOf(builds).filter((b) => !gone.has(b.attributes['spid'] ?? ''))
  if (kept === list && (builds === undefined || left.length === elementsOf(builds).length)) return timing
  return withChildren(timing, timing.children.flatMap((c) => (c === list ? [kept] : c === builds ? (left.length === 0 ? [] : [withChildren(builds, left)]) : [c])))
}
export const timingOf = (slide: Element): Element | undefined => at(slide, 'p:timing')
