import { child, elementsOf, everyElement, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { fieldsIn } from './fields.ts'
import { idOf } from './tree.ts'

const content = (p: Element): readonly Element[] => elementsOf(p).filter((c) => c.name !== 'w:pPr')
const ends = (e: Element, kind: string): boolean => [...everyElement(e)].some((x) => x.name === 'w:fldChar' && x.attributes['w:fldCharType'] === kind)
const hasWords = (e: Element): boolean => [...everyElement(e)].some((x) => x.name === 'w:t' || x.name === 'w:tab')
const without = (p: Element, gone: readonly Element[]): Element => withChildren(p, elementsOf(p).filter((c) => !gone.includes(c)))

export interface ContentsLines { readonly holder: Element; readonly paragraphs: readonly Element[]; readonly lines: readonly Element[]; readonly opening: readonly Element[]; readonly closing: Element; readonly tail: Element | undefined }
export function linesIn(doc: DocReader, paragraphs: readonly Element[]): ContentsLines | undefined {
  const [first] = paragraphs, last = paragraphs.at(-1), id = first === undefined ? undefined : idOf(first), story = id === undefined ? undefined : doc.storyOf(id)
  if (first === undefined || last === undefined || id === undefined || story === undefined) return undefined
  const holder = story.pathTo(id).at(-2) ?? story.container, at = elementsOf(holder).indexOf(first), beside = elementsOf(holder).slice(at, at + paragraphs.length)
  if ((holder.name !== 'w:body' && holder.name !== 'w:sdtContent') || at < 0 || beside.some((e, i) => e !== paragraphs[i]) || paragraphs.some((p) => child(child(p, 'w:pPr'), 'w:sectPr') !== undefined)) return undefined
  const start = content(first), until = start.findIndex((e) => ends(e, 'separate')), opening = start.slice(0, until + 1), closing = content(last).at(-1)
  if (until < 0 || opening.some((e) => e.name !== 'w:r' || hasWords(e)) || closing?.name !== 'w:r' || !ends(closing, 'end') || hasWords(closing)) return undefined
  const tail = last !== first && content(last).length === 1 ? last : undefined
  const lines = paragraphs.filter((p) => p !== tail).map((p) => (p === first || p === last ? without(p, [...(p === first ? opening : []), ...(p === last ? [closing] : [])]) : p))
  return { holder, paragraphs, lines, opening, closing, tail }
}
export function paragraphsOf({ opening, closing, tail }: ContentsLines, lines: readonly Element[]): readonly Element[] {
  const out = lines.map((p, i) => {
    const settings = child(p, 'w:pPr'), begins = i === 0 ? opening : [], finishes = tail === undefined && i === lines.length - 1 ? [closing] : []
    return begins.length + finishes.length === 0 ? p : withChildren(p, [...(settings === undefined ? [] : [settings]), ...begins, ...content(p), ...finishes])
  })
  return tail === undefined ? out : [...out, tail]
}
export const contentsThere = (doc: DocReader): readonly { readonly code: string; readonly paragraphs: readonly Element[] }[] => {
  const all = doc.paragraphs
  return all.some((p) => doc.holds(p).contents) ? fieldsIn(all).filter((f) => f.ended && f.name === 'TOC' && !/\\c\s/i.test(f.code)).map((f) => ({ code: f.code, paragraphs: f.paragraphs.flatMap((id) => doc.find(id) ?? []) })) : []
}
