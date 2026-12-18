import { elementsOf, isElement, mapElements, withAttributes, type Element, type Node } from '@office/ooxml'
import type { ByHand } from './rewritten-by-office.ts'

export const part = (name: string, attributes: Readonly<Record<string, string>> = {}, ...children: readonly Node[]): Element => ({ name, attributes, children })
const aboutNames: readonly string[] = ['p:nvSpPr', 'p:nvPicPr', 'p:nvGraphicFramePr', 'p:nvGrpSpPr', 'p:nvCxnSpPr']
export const nameOf = (shape: Element): string | undefined => elementsOf(elementsOf(shape).find((c) => aboutNames.includes(c.name)) ?? part('none')).find((c) => c.name === 'p:cNvPr')?.attributes['name']
const shapeTags: readonly string[] = ['p:sp', 'p:pic', 'p:graphicFrame', 'p:grpSp', 'p:cxnSp']
export const textIn = (e: Element): string => (e.name === 'a:t' ? e.children.filter((c) => typeof c === 'string').join('') : elementsOf(e).map(textIn).join(''))
const isSlide = (path: string, tree: Element, says: string): boolean => path.startsWith('ppt/slides/') && textIn(tree).includes(says)

export const onSlide = (says: string, change: (tree: Element) => Element): ByHand => (path, tree) => (isSlide(path, tree, says) ? change(tree) : tree)
export const onMain = (change: (main: Element) => Element): ByHand => (path, tree) => (path === 'ppt/presentation.xml' ? change(tree) : tree)
export const all = (...changes: readonly ByHand[]): ByHand => (path, tree) => changes.reduce((now, change) => change(path, now), tree)
export const shape = (name: string, change: (shape: Element) => Element | readonly Element[]) => (tree: Element): Element => mapElements(tree, (e) => {
  const children = e.children.flatMap((c): readonly Node[] => { if (!isElement(c) || !shapeTags.includes(c.name) || nameOf(c) !== name) return [c]; const next = change(c); return 'name' in next ? [next] : next })
  return children.every((c, i) => c === e.children[i]) && children.length === e.children.length ? e : { ...e, children }
})
export const said = (from: string, to: string) => (e: Element): Element => mapElements(e, (t) => (t.name === 'a:t' && textIn(t).includes(from) ? { ...t, children: [textIn(t).replace(from, to)] } : t))
export const within = (name: string, change: (e: Element) => Element) => (e: Element): Element => mapElements(e, (c) => (c.name === name ? change(c) : c))
export const renamed = (name: string, number: string) => (e: Element): Element => {
  let first = true
  return mapElements(e, (c) => { if (c.name !== 'p:cNvPr' || !first) return c; first = false; return withAttributes(c, { name, id: number }) })
}
export const textBox = (name: string, number: string, text: string, x = 1_000_000, y = 5_000_000): Element => part('p:sp', {},
  part('p:nvSpPr', {}, part('p:cNvPr', { id: number, name }), part('p:cNvSpPr', { txBox: '1' }), part('p:nvPr')),
  part('p:spPr', {}, part('a:xfrm', {}, part('a:off', { x: String(x), y: String(y) }), part('a:ext', { cx: '2000000', cy: '400000' })), part('a:prstGeom', { prst: 'rect' }, part('a:avLst')), part('a:noFill')),
  part('p:txBody', {}, part('a:bodyPr', { wrap: 'square' }), part('a:lstStyle'), part('a:p', {}, part('a:r', {}, part('a:rPr', { lang: 'en-GB' }), part('a:t', {}, text)))))
export const addedToSlide = (...shapes: readonly Element[]) => within('p:spTree', (tree) => ({ ...tree, children: [...tree.children, ...shapes] }))
