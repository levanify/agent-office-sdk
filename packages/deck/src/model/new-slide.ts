import { type Context } from '@office/core'
import { child, element, elementsOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import { isFoot, placeholderType, placeholderLike } from './inherit.ts'
import { namespaces, ownId } from './names.ts'
import { order } from './order.data.ts'
import { replaced } from './pieces.ts'
import { withChangedText } from './read-body.ts'
import { placeholderOf } from './shapes.ts'
import { freeName, numberFor, shapeElements, treeRoot } from './shape-tree.ts'
import { newShapeId } from './targets.ts'
import { changeParagraphs, emptyBody, paragraphText, plainText, replaceWhole } from './text-body.ts'

export const emptyGroup = (): readonly Element[] => [
  element('p:nvGrpSpPr', {}, [element('p:cNvPr', { id: 1, name: '' }), element('p:cNvGrpSpPr'), element('p:nvPr')]),
  element('p:grpSpPr', {}, [element('a:xfrm', {}, [element('a:off', { x: 0, y: 0 }), element('a:ext', { cx: 0, cy: 0 }), element('a:chOff', { x: 0, y: 0 }), element('a:chExt', { cx: 0, cy: 0 })])]),
]
const names: ReadonlyMap<string, string> = new Map([['title', 'Title'], ['ctrTitle', 'Title'], ['subTitle', 'Subtitle'], ['body', 'Text Placeholder'], ['obj', 'Content Placeholder'], ['pic', 'Picture Placeholder'], ['chart', 'Chart Placeholder'], ['tbl', 'Table Placeholder'], ['dt', 'Date Placeholder'], ['ftr', 'Footer Placeholder'], ['sldNum', 'Slide Number Placeholder']])
export const isTitle = (type: string): boolean => type === 'title' || type === 'ctrTitle'

export function withLevels(body: Element, text: string): Element {
  const lines = plainText(text).split('\n'), tabs = lines.map((line) => Math.min(8, /^\t*/.exec(line)?.[0].length ?? 0))
  let next = replaceWhole(body, lines.map((line, i) => line.slice(tabs[i] ?? 0)).join('\n')), number = -1, start = 0
  if (tabs.every((n) => n === 0)) return next
  const starts: number[] = []
  for (const p of elementsOf(next).filter((e) => e.name === 'a:p')) { starts.push(start); start += paragraphText(p).length + 1 }
  for (const from of starts) {
    number++
    const level = tabs[number] ?? 0
    if (level > 0) next = changeParagraphs(next, { from, to: from }, (settings) => withAttributes(settings, { lvl: level }))
  }
  return next
}

export function placeholderFrom(source: Element, on: Element | undefined, beside: number, context: Pick<Context, 'ids'>): Element | undefined {
  const ph = placeholderOf(source)
  if (ph === undefined) return undefined
  const type = placeholderType(ph), id = newShapeId(context)
  return element('p:sp', { [ownId]: id }, [
    element('p:nvSpPr', {}, [element('p:cNvPr', { id: numberFor(id, on), name: freeName(on, names.get(type) ?? 'Placeholder', beside) }), element('p:cNvSpPr', {}, [element('a:spLocks', { noGrp: '1' })]), element('p:nvPr', {}, [element('p:ph', { type: ph.attributes['type'], orient: ph.attributes['orient'], sz: ph.attributes['sz'], idx: ph.attributes['idx'] })])]),
    element('p:spPr'), emptyBody('p:txBody'),
  ])
}
export const withBody = (shape: Element, change: (body: Element) => Element): Element => replaced(shape, ['p:txBody'], [withChangedText(change(child(shape, 'p:txBody') ?? emptyBody('p:txBody')))], order.shape)
export function footFrom(tree: Element | undefined, type: string): Element | undefined {
  return shapeElements(treeRoot(tree)).find((s) => { const ph = placeholderOf(s); return ph !== undefined && placeholderType(ph) === type })
}

export interface SlideContent { readonly title?: string | undefined; readonly texts?: readonly string[] | undefined }
export function slideFromLayout(layout: Element, content: SlideContent, neighbour: Element | undefined, context: Pick<Context, 'ids'>): { readonly tree: Element; readonly boxes: number; readonly title: boolean } {
  const shapes: Element[] = []
  let boxes = 0, title = false
  for (const source of shapeElements(treeRoot(layout))) {
    const ph = placeholderOf(source), type = ph === undefined ? undefined : placeholderType(ph)
    if (type === undefined || (isFoot(type) && footFrom(neighbour, type) === undefined)) continue
    const shape = placeholderFrom(source, undefined, shapes.length, context)
    if (shape === undefined) continue
    if (isFoot(type)) { const like = child(footFrom(neighbour, type), 'p:txBody'); shapes.push(like === undefined ? shape : replaced(shape, ['p:txBody'], [like], order.shape)); continue }
    const text = isTitle(type) ? content.title : content.texts?.[boxes]
    if (isTitle(type)) title = true; else boxes++
    shapes.push(text === undefined ? shape : withBody(shape, (body) => withLevels(body, text)))
  }
  return { boxes, title, tree: element('p:sld', { 'xmlns:a': namespaces.a, 'xmlns:r': namespaces.r, 'xmlns:p': namespaces.p }, [element('p:cSld', {}, [element('p:spTree', {}, [...emptyGroup(), ...shapes])]), element('p:clrMapOvr', {}, [element('a:masterClrMapping')])]) }
}

export function ontoLayout(slide: Element, before: Element | undefined, after: Element, context: Pick<Context, 'ids'>): Element {
  const taken = new Set<Element>(), targets = shapeElements(treeRoot(after)).filter((s) => { const ph = placeholderOf(s); return ph !== undefined && !isFoot(placeholderType(ph)) })
  const matched = (shape: Element): Element | undefined => {
    const ph = placeholderOf(shape)
    if (ph === undefined || isFoot(placeholderType(ph))) return shape
    const was = placeholderOf(placeholderLike(before, ph, true)) ?? ph, type = placeholderType(was), kind = (t: string): string => (isTitle(t) ? 'title' : 'body')
    const target = targets.find((t) => !taken.has(t) && placeholderOf(t)?.attributes['idx'] === ph.attributes['idx'] && kind(placeholderType(placeholderOf(t) ?? ph)) === kind(type)) ?? targets.find((t) => !taken.has(t) && kind(placeholderType(placeholderOf(t) ?? ph)) === kind(type))
    const empty = shape.name === 'p:sp' && elementsOf(child(shape, 'p:txBody') ?? shape).filter((e) => e.name === 'a:p').every((p) => paragraphText(p) === '')
    if (target === undefined) return empty ? undefined : shape
    taken.add(target)
    const next = placeholderOf(target)
    if (next === undefined) return shape
    const about = (e: Element): Element => withChildren(e, e.children.map((c) => (typeof c === 'string' ? c : c.name === 'p:ph' ? { ...next, children: c.children } : c.name.startsWith('p:nv') ? about(c) : c)))
    return about(shape)
  }
  const tree = treeRoot(slide)
  let more = 0
  const kept = (tree?.children ?? []).flatMap((c) => { if (typeof c === 'string' || (c.name !== 'p:sp' && c.name !== 'p:pic' && c.name !== 'p:graphicFrame')) return [c]; const next = matched(c); return next === undefined ? [] : [next] })
  const added = targets.filter((t) => !taken.has(t)).flatMap((t) => { const shape = placeholderFrom(t, slide, more++, context); return shape === undefined ? [] : [shape] })
  const end = kept.findIndex((c) => typeof c !== 'string' && c.name === 'p:extLst')
  const children = end < 0 ? [...kept, ...added] : [...kept.slice(0, end), ...added, ...kept.slice(end)]
  return withChildren(slide, slide.children.map((c) => (typeof c === 'string' || c.name !== 'p:cSld' ? c : withChildren(c, c.children.map((t) => (typeof t === 'string' || t.name !== 'p:spTree' ? t : withChildren(t, children)))))))
}
