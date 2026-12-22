import { child, type Element, element, elementsOf, everyElement, withChildren } from '@office/ooxml'
import type { BlockId } from './ids.ts'
import { readInline, wrappers, type Piece } from './inline.ts'
import { changeRuns, insertAt, joinedRuns, splitAt, textNode } from './inline-tree.ts'
import { outsideRevisions } from './outside-revisions.ts'
import { drop, put, valueOf, withId, withProperties } from './tree.ts'
import { fieldsIn, opened, wholeStretch, withoutNodes } from './whole-stretches.ts'

const signs: ReadonlyMap<string, () => Element> = new Map<string, () => Element>([
  ['\u00ad', () => element('w:softHyphen')],
  ['\t', () => element('w:tab')],
  ['\v', () => element('w:br')],
  ['\f', () => element('w:br', { 'w:type': 'page' })],
  ['\u000E', () => element('w:br', { 'w:type': 'column' })],
])
export const cleanText = (text: string): string => text.replaceAll(/\r\n?/g, '\n').replaceAll('\uFFFC', '')
export function textNodes(text: string): readonly Element[] {
  const out: Element[] = []
  let from = 0
  for (let i = 0; i <= text.length; i++) {
    const sign = signs.get(text.charAt(i))
    if (sign === undefined && i < text.length) continue
    if (i > from) out.push(textNode(text.slice(from, i)))
    if (sign !== undefined) out.push(sign())
    from = i + 1
  }
  return out
}
export const runOf = (text: string, look: Element | undefined): Element =>
  element('w:r', {}, [look, ...textNodes(text)])

const noteLook = (piece: Piece): boolean => piece.kind === 'note' || piece.kind === 'object'
export function lookAt(p: Element, offset: number, replacing: boolean): Element | undefined {
  const pieces = readInline(p).pieces.filter((x) => x.deleted === undefined && x.to > x.from && x.run !== undefined),
    texts = pieces.filter((x) => !noteLook(x))
  const inside = replacing ? texts.find((x) => x.to > offset) : texts.findLast((x) => x.from < offset),
    found = inside ?? texts.at(replacing ? -1 : 0)
  const look = found === undefined ? child(child(p, 'w:pPr'), 'w:rPr') : child(found.run, 'w:rPr')
  if (look === undefined) return undefined
  const own = drop(look, 'w:rPrChange', 'w:ins', 'w:del', 'w:moveFrom', 'w:moveTo'),
    leaves = !replacing && found?.link !== undefined && found.to === offset
  const plain = leaves ? drop(own, 'w:rStyle') : own
  return plain.children.length === 0 ? undefined : plain
}

const fieldsWithin = (p: Element, from: number, to: number): ReadonlySet<Element> =>
  new Set(
    fieldsIn(p)
      .filter((f) => f.from >= from && f.to <= to && (f.to > f.from || (from < f.to && f.to < to)))
      .flatMap((f) => f.nodes),
  )
const emptied: ReadonlySet<string> = new Set([
  'w:hyperlink',
  'w:smartTag',
  'w:ins',
  'w:moveTo',
  'w:fldSimple',
  'w:dir',
  'w:bdo',
])
function withoutEmpty(parent: Element): Element {
  const children = parent.children.flatMap((c) => {
    if (typeof c === 'string' || !wrappers.has(c.name)) return [c]
    const next = withoutEmpty(c),
      own = c.name === 'w:sdt' && (valueOf(child(c, 'w:sdtPr'), 'w:tag') ?? '').startsWith('office:')
    const nothing =
      next.children.every((x) => typeof x !== 'string' && x.name === 'w:sdtPr') ||
      (own && elementsOf(child(next, 'w:sdtContent') ?? next).length === 0)
    return (emptied.has(c.name) || own) && nothing && (next !== c || next.children.length === 0) ? [] : [next]
  })
  return children.length === parent.children.length && children.every((c, i) => c === parent.children[i])
    ? parent
    : withChildren(parent, children)
}

export function replacedText(
  whole: Element,
  from: number,
  to: number,
  text: string,
  look = lookAt(whole, from, to > from),
): Element {
  const p = opened(whole, from, to),
    fresh = textNodes(text).length === 0 ? [] : [runOf(text, look)],
    ours = new Set(fresh)
  if (to <= from) return joinedRuns(outsideRevisions(insertAt(p, from, fresh), ours))
  const split = splitAt(splitAt(p, from), to),
    gone = fieldsWithin(split, from, to)
  const placed: Element[] = []
  const next = changeRuns(split, (run, start, end, fields) => {
    const inside = start >= from && end <= to && end > start
    if (!inside) return [run]
    const kept =
      run.name === 'w:r'
        ? withChildren(
            run,
            elementsOf(run).filter(
              (node) =>
                node.name === 'w:rPr' ||
                (!gone.has(node) &&
                  (node.name === 'w:fldChar' ||
                    node.name === 'w:instrText' ||
                    node.name === 'w:commentReference' ||
                    node.name === 'w:annotationRef')),
            ),
          )
        : undefined
    const first = placed.length === 0 && (fields === 1 || gone.size === 0) ? fresh : []
    placed.push(...first)
    return [...first, ...(kept === undefined || elementsOf(kept).every((node) => node.name === 'w:rPr') ? [] : [kept])]
  }).element
  const bare = withoutNodes(next, gone)
  return joinedRuns(
    withoutEmpty(outsideRevisions(placed.length > 0 || fresh.length === 0 ? bare : insertAt(bare, from, fresh), ours)),
  )
}

export type LookChange = (look: Element) => Element
export function restyled(p: Element, first: number, last: number, change: LookChange): Element {
  if (last <= first) return p
  const { from, to } = wholeStretch(p, { from: first, to: last })
  const split = splitAt(splitAt(p, from), to)
  return joinedRuns(
    changeRuns(split, (run, start, end) =>
      run.name === 'w:r' && start >= from && end <= to && (end > start || (start > from && end < to))
        ? [withProperties(run, 'w:rPr', change)]
        : [run],
    ).element,
  )
}
export const restyledMark = (p: Element, change: LookChange): Element =>
  withProperties(p, 'w:pPr', (settings) => {
    const before = child(settings, 'w:rPr') ?? element('w:rPr'),
      next = change(before)
    return next.children.length === 0 ? drop(settings, 'w:rPr') : put(settings, next)
  })

const beginsField = (c: Element): boolean =>
  elementsOf(c).some((node) => node.name === 'w:fldChar' && node.attributes['w:fldCharType'] === 'begin')
const begins: ReadonlySet<string> = new Set(['w:bookmarkStart', 'w:commentRangeStart', 'w:permStart'])
export function divided(parent: Element, offset: number): readonly [Element, Element] {
  const left: (Element | string)[] = [],
    right: (Element | string)[] = []
  let at = 0
  for (const c of parent.children) {
    if (typeof c === 'string' || c.name === 'w:pPr') {
      left.push(c)
      continue
    }
    const length = readInline({ name: 'w:p', attributes: {}, children: [c] }).text.length
    if (at >= offset && (length > 0 || right.length > 0 || beginsField(c) || begins.has(c.name))) right.push(c)
    else if (at + length <= offset) left.push(c)
    else {
      const body = c.name === 'w:sdt' ? child(c, 'w:sdtContent') : undefined,
        [a, b] = divided(body ?? c, offset - at)
      left.push(
        body === undefined
          ? a
          : withChildren(
              c,
              c.children.map((x) => (x === body ? a : x)),
            ),
      )
      right.push(...(body === undefined ? [b] : b.children))
    }
    at += length
  }
  return [withChildren(parent, left), withChildren(parent, right)]
}
const without = (e: Element, gone: ReadonlySet<Element>): Element =>
  withChildren(
    e,
    e.children.flatMap((c): readonly (string | Element)[] =>
      typeof c === 'string' ? [c] : gone.has(c) ? [] : [without(c, gone)],
    ),
  )
function endedInFirst([first, rest]: readonly [Element, Element]): readonly [Element, Element] {
  const named = (e: Element, name: string): readonly Element[] => [...everyElement(e)].filter((x) => x.name === name),
    ended = new Set(named(first, 'w:bookmarkEnd').map((e) => e.attributes['w:id']))
  const open = new Set(
      named(first, 'w:bookmarkStart')
        .map((e) => e.attributes['w:id'])
        .filter((id) => !ended.has(id)),
    ),
    ends = named(rest, 'w:bookmarkEnd').filter((e) => open.has(e.attributes['w:id']))
  return ends.length === 0
    ? [first, rest]
    : [withChildren(first, [...first.children, ...ends]), without(rest, new Set(ends))]
}
export function splitParagraphAt(
  whole: Element,
  offset: number,
  id: BlockId,
  nextStyle?: string,
): readonly [Element, Element] {
  const p = opened(whole, offset, offset),
    [first, rest] = endedInFirst(divided(splitAt(p, offset), offset)),
    settings = child(p, 'w:pPr'),
    section = child(settings, 'w:sectPr')
  const atEnd = offset >= readInline(p).text.length,
    own = settings === undefined ? undefined : drop(settings, 'w:pPrChange')
  const plain =
    own === undefined
      ? undefined
      : withProperties({ name: 'x', attributes: {}, children: [own] }, 'w:pPr', (s) => {
          const look = child(s, 'w:rPr'),
            kept = drop(s, 'w:pageBreakBefore')
          return look === undefined ? kept : put(kept, drop(look, 'w:ins', 'w:del', 'w:moveFrom', 'w:moveTo'))
        })
  const after =
    atEnd && nextStyle !== undefined
      ? element('w:pPr', {}, [element('w:pStyle', { 'w:val': nextStyle }), section])
      : child(plain, 'w:pPr')
  const second: Element = {
    name: 'w:p',
    attributes: {},
    children: [...(after === undefined ? [] : [after]), ...rest.children],
  }
  return [
    joinedRuns(section === undefined ? first : withProperties(first, 'w:pPr', (s) => drop(s, 'w:sectPr'))),
    withId(joinedRuns(second), id),
  ]
}
export function joinedParagraphs(first: Element, second: Element): Element {
  const empty = readInline(first).text === '',
    settings = child(empty ? second : first, 'w:pPr'),
    section = child(child(second, 'w:pPr'), 'w:sectPr')
  const rest = (p: Element): readonly Element[] => elementsOf(p).filter((c) => c.name !== 'w:pPr')
  const own = section === undefined || empty ? settings : put(settings ?? element('w:pPr'), section)
  return joinedRuns(withChildren(first, [...(own === undefined ? [] : [own]), ...rest(first), ...rest(second)]))
}
