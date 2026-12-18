import { wordAround } from '@office/draw/editor'
import { child } from '@office/ooxml'
import { readReference } from '../model/relations.ts'
import { aboutShape } from '../model/shape-tree.ts'
import type { DeckView } from './deck-view.ts'
import type { Part } from './raw-edits.ts'

export interface LinkTarget { readonly at: string; readonly to: string; readonly how: { readonly part?: Part; readonly whole?: boolean } }
export interface NumberPlace { readonly at: string; readonly part?: Part }
const said = (link: string): string => link.replace(/^#(\d+)$/, 'Slide $1').replace(/^mailto:/, '')

export function linkTargetOf(view: DeckView): LinkTarget {
  const { writing, choice } = view, [shape = ''] = choice.shapes, at = view.addressOf(shape)
  if (writing === undefined) {
    const element = view.elementOf(shape), reference = readReference(child(element === undefined ? undefined : aboutShape(element), 'a:hlinkClick')?.attributes['r:id']), number = reference === undefined ? 0 : view.deck.slides.findIndex((s) => s.path === reference.target) + 1
    return { at, to: reference === undefined ? '' : reference.external ? said(reference.target) : `Slide ${number}`, how: { whole: true } }
  }
  const { part, spot, laid, paragraphs } = writing, start = paragraphs.slice(0, spot.paragraph).reduce((sum, text) => sum + text.length + 1, 0), here = part.from - start, pieces = (laid?.paragraphs[spot.paragraph]?.runs ?? []).reduce<readonly { readonly from: number; readonly to: number; readonly link: string | undefined }[]>((all, run) => {
    const last = all.at(-1), from = last?.to ?? 0, to = from + run.text.length
    return last !== undefined && last.link === run.link ? [...all.slice(0, -1), { ...last, to }] : [...all, { from, to, link: run.link }]
  }, []), linked = pieces.find((p) => p.link !== undefined && here >= p.from && here <= p.to)
  if (linked?.link !== undefined && part.from === part.to) return { at: writing.at, to: said(linked.link), how: { part: { from: start + linked.from, to: start + linked.to } } }
  const word = wordAround(paragraphs[spot.paragraph] ?? '', here), over = part.from === part.to ? { from: start + word.from, to: start + word.to } : part
  return over.from === over.to ? { at, to: '', how: { whole: true } } : { at: writing.at, to: linked?.link === undefined ? '' : said(linked.link), how: { part: over } }
}
export function numberPlaceOf(view: DeckView): NumberPlace | undefined {
  const { writing, choice: { shapes: [shape], cells } } = view
  if (writing !== undefined) return { at: writing.at, part: writing.part }
  if (shape === undefined) return undefined
  if (cells !== undefined) return { at: `${view.addressOf(shape)}/${cells.from.row}/${cells.from.column}` }
  const words = view.facts.shape?.words ?? 0
  return { at: view.addressOf(shape), ...(words === 0 ? {} : { part: { from: 0, to: words } }) }
}
