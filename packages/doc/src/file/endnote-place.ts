import { child, element, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { noteMarks } from '../model/footnote-numbers.ts'
import { drop, put, setting, valueOf } from '../model/tree.ts'

export const endnotesNote = 'Word puts all endnotes in one place. In our pages they stand at the end of some sections.'
const places = { section: 'sectEnd', document: 'docEnd' } as const

export interface EndnotePlace {
  readonly place: keyof typeof places
  readonly mixed: boolean
}
export function endnotePlace(doc: DocReader): EndnotePlace | undefined {
  const [place, ...others] = new Set(
    [...noteMarks(doc, 'endnote').values()].map((mark) => mark.placement ?? ('document' as const)),
  )
  return place === undefined ? undefined : { place, mixed: others.length > 0 }
}
export function withEndnotePlace(settings: Element, { place }: EndnotePlace): Element {
  const own = child(settings, 'w:endnotePr') ?? element('w:endnotePr')
  if ((valueOf(own, 'w:pos') ?? places.document) === places[place]) return settings
  return put(settings, withChildren(own, [setting('w:pos', places[place]), ...drop(own, 'w:pos').children]))
}
