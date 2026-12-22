import { noteMarks } from '../model/footnote-numbers.ts'
import { elementsOf } from '@office/ooxml'
import { picturesOf, textOfBlock } from '../model/address.ts'
import { captionIn } from '../model/captions.ts'
import type { DocReader } from '../model/doc.ts'
import { headingsOf } from '../model/headings.ts'
import { targetsIn } from '../model/named-bookmarks.ts'
import type { DocView } from './doc-view.ts'

export interface Target {
  readonly at: string
  readonly block: string
  readonly says: string
  readonly kind: 'heading' | 'caption' | 'footnote' | 'bookmark' | 'range' | 'table' | 'picture'
  readonly label?: string
  readonly numbered: boolean
}
const short = (text: string): string => {
  const one = text.replace(/[\s\uFFFC]+/g, ' ').trim()
  return one.length > 70 ? `${one.slice(0, 68)}...` : one
}
export function referenceTargets(doc: DocReader): readonly Target[] {
  const headings = headingsOf(doc).map((h): Target => ({
    at: h.block,
    block: h.block,
    says: `${h.label === '' ? '' : `${h.label} `}${short(h.text)}`,
    kind: 'heading',
    numbered: h.label !== '',
  }))
  const captions = doc.blocks.flatMap((b): readonly Target[] =>
    b.kind === 'paragraph' && captionIn(doc, b.id, b.element) !== undefined
      ? [{ at: b.id, block: b.id, says: short(doc.inline(b.element).text), kind: 'caption', numbered: true }]
      : [],
  )
  const marks = noteMarks(doc)
  const notes = doc.footnotes.flatMap((id, i): readonly Target[] => {
    const e = doc.find(id)
    const mark = marks.get(e?.attributes['w:id'] ?? '')
    const label = mark && mark.label !== '' ? mark.label : String(i + 1)
    return e === undefined
      ? []
      : [
          {
            at: id,
            block: id,
            label,
            says: `Footnote ${label}: ${short(
              elementsOf(e)
                .map((p) => textOfBlock(doc, p))
                .join(' '),
            )}`,
            kind: 'footnote',
            numbered: true,
          },
        ]
  })
  const bookmarks = targetsIn(doc).targets.map(({ first, last, name }): Target => ({
    at: 'bookmark ' + name,
    block: first,
    says: 'Bookmark ' + name,
    kind: first === last ? 'bookmark' : 'range',
    numbered: false,
  }))
  return [...headings, ...captions, ...notes, ...bookmarks]
}
export function captionTargets(doc: DocReader): readonly Target[] {
  const tables = doc.blocks
    .filter((b) => b.kind === 'table')
    .map((b): Target => ({
      at: b.id,
      block: b.id,
      says: `Table ${b.number}: ${short(textOfBlock(doc, b.element))}`,
      kind: 'table',
      numbered: false,
    }))
  const pictures = picturesOf(doc).flatMap((p, i): readonly Target[] =>
    doc.blockAt(p.block) === undefined
      ? []
      : [
          {
            at: p.block,
            block: p.block,
            says: p.chart ? `Chart ${i + 1}` : `Picture ${i + 1}`,
            kind: 'picture',
            numbered: false,
          },
        ],
  )
  return [...tables, ...pictures]
}
const number = { value: 'number', says: 'Its number' } as const,
  page = { value: 'page', says: 'Its page' } as const,
  text = { value: 'text', says: 'Its words' } as const
export function shownKinds(target: Target | undefined): readonly { readonly value: string; readonly says: string }[] {
  if (target?.kind === 'caption')
    return [
      { value: 'number', says: 'Label and number, such as Figure 3' },
      { value: 'whole', says: 'All of it' },
      text,
      page,
    ]
  if (target?.kind === 'range') return [page]
  if (target?.kind === 'footnote') return [number, page]
  return target?.numbered === true ? [number, text, page] : [text, page]
}
export const captionNear = (view: DocView): string =>
  view.state.picture ?? view.look.table?.table ?? view.over.from.block
