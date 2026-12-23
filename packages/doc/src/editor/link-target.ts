import { wordAround, type Spot } from '@office/draw/editor'
import { writeSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { markOf, readBlockId, textOffset } from '../model/ids.ts'
import { bookmarksOf } from '../model/reference-numbers.ts'
import type { DocView } from './doc-view.ts'
import type { Reach } from './raw-edits.ts'
import { textIn } from './stretch-edits.ts'

export interface LinkHere extends Reach {
  readonly to: number
  readonly from: number
  readonly target: string
}
const own = '#'
export function linkAt(doc: DocReader, { block, at }: Spot): LinkHere | undefined {
  const id = readBlockId(block),
    p = id === undefined ? undefined : doc.find(id)
  if (id === undefined || p?.name !== 'w:p') return undefined
  const { pieces } = doc.inline(p),
    here =
      pieces.find((x) => x.link !== undefined && at >= x.from && at < x.to) ??
      pieces.find((x) => x.link !== undefined && at === x.to),
    link = here?.link
  if (link === undefined) return undefined
  const all = pieces.filter((x) => x.link === link),
    target =
      link.attributes['w:anchor'] === undefined
        ? doc.relation(doc.storyOf(id)?.path ?? doc.main, link.attributes['r:id'])?.target
        : `${own}${link.attributes['w:anchor']}`
  return target === undefined
    ? undefined
    : { from: Math.min(...all.map((x) => x.from)), to: Math.max(...all.map((x) => x.to)), target }
}
export function bookmarkSpot(doc: DocReader, target: string): Spot | undefined {
  const name = target.startsWith(own) ? target.slice(1) : target
  for (const p of doc.paragraphs) {
    const mark = doc.holds(p).bookmarks
        ? bookmarksOf(p).find(([kind, , called]) => kind === 'start' && called === name)
        : undefined,
      block = p.attributes['k']
    if (mark !== undefined && block !== undefined) return { block, at: mark[3] }
  }
  return undefined
}
export interface WordsHere extends Reach {
  readonly block: string
  readonly words: string
}
export function wordsHere({ over, doc }: DocView, wide: boolean): WordsHere {
  const { from, to } = over,
    text = textIn(doc, from.block),
    end = from.block === to.block ? to.at : text.length,
    word = wordAround(text, from.at),
    reach =
      from.at === end && wide && /[\p{L}\p{N}]/u.test(text.slice(word.from, word.to))
        ? word
        : { from: from.at, to: end }
  return { block: from.block, ...reach, words: text.slice(reach.from, reach.to).replaceAll('\uFFFC', '') }
}
export interface LinkTarget extends WordsHere {
  readonly target: string
}
export function linkTargetOf(view: DocView): LinkTarget {
  const here = wordsHere(view, true),
    link = linkAt(view.doc, view.over.from)
  if (link === undefined || (view.over.from.block === view.over.to.block && view.over.to.at > link.to))
    return { ...here, target: '' }
  if (link.target.startsWith(own) && !link.target.startsWith('#_'))
    return {
      block: here.block,
      from: link.from,
      to: link.to,
      words: textIn(view.doc, here.block).slice(link.from, link.to),
      target: 'bookmark ' + link.target.slice(1),
    }
  const spot = link.target.startsWith(own) ? bookmarkSpot(view.doc, link.target) : undefined
  return {
    block: here.block,
    from: link.from,
    to: link.to,
    words: textIn(view.doc, here.block).slice(link.from, link.to),
    target: spot === undefined ? link.target.replace(/^mailto:/, '') : textIn(view.doc, spot.block).trim().slice(0, 80),
  }
}
export function anchorHere(view: DocView): string {
  const { picture } = view.state,
    { block, from, to } = wordsHere(view, false),
    id = readBlockId(block)
  if (picture !== undefined) {
    const [at, drawing] = picture.split('/d'),
      home = readBlockId(at)
    if (home !== undefined && drawing !== undefined) return writeSpot({ block: home, drawing })
  }
  return id === undefined
    ? block
    : writeSpot({
        block: id,
        ...(from === to
          ? {}
          : { words: { from: textOffset(from), to: textOffset(to), was: markOf(textIn(view.doc, block)) } }),
      })
}
