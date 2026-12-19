import type { Recorded } from '@office/core'
import { elementsOf, writeXml, type Element } from '@office/ooxml'
import { contextFrom, openedFrom, settling, type OpenDocument } from './sample-document.ts'

const isLine = (e: Element): boolean => e.name === 'w:p' && /PAGEREF _Toc| TOC /.test(writeXml(e, false))
const isOwnMark = (e: Element): boolean => e.attributes['w:name']?.startsWith('_TocH') === true
export function withoutContents(e: Element): Element {
  const own = new Set(elementsOf(e).filter(isOwnMark).map((m) => m.attributes['w:id']))
  return { ...e, children: e.children.flatMap((c): readonly (string | Element)[] => (typeof c === 'string' ? [c] : isLine(c) || (c.name.startsWith('w:bookmark') && own.has(c.attributes['w:id'])) ? [] : [withoutContents(c)])) }
}
const wordsIn = (e: Element): string => elementsOf(e).map((c) => (c.name === 'w:t' ? c.children.filter((t) => typeof t === 'string').join('') : c.name === 'w:tab' ? '\t' : wordsIn(c))).join('')
const linesOfContents = ({ reader }: OpenDocument): readonly string[] => reader.paragraphs.filter(isLine).map(wordsIn)
export function contentsStand(file: OpenDocument): boolean | undefined {
  const lines = linesOfContents(file)
  if (lines.length === 0) return undefined
  const fresh = openedFrom(file.save())
  return 'refusal' in fresh.request([{ edit: 'updateContents', contents: 'contents 1' }], contextFrom('fresh'), settling) ? undefined : linesOfContents(fresh).join('\n') === lines.join('\n')
}
export function writesLines({ reader }: OpenDocument, { touched }: Recorded): boolean {
  const said = JSON.stringify(touched)
  return reader.paragraphs.filter(isLine).some((p) => said.includes(p.attributes['k'] ?? ''))
}
