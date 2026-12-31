import type { Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { idOf } from './tree.ts'
import { objectCharacter } from './inline.ts'
import { withinOf } from './what-is-drawn.ts'

export function drawnText(doc: DocReader, p: Element, from = 0, to = Number.MAX_SAFE_INTEGER): string {
  const within = withinOf(doc, idOf(p))
  return within.gone
    ? ''
    : doc
        .inline(p)
        .pieces.filter(
          (x) =>
            x.deleted === undefined &&
            x.to > from &&
            x.from < to &&
            (x.run === undefined || !doc.formatting.run(x.run, p, within.layers).hidden),
        )
        .map((x) => x.text.slice(Math.max(0, from - x.from), to - x.from))
        .join('')
}
export const drawnWords = (doc: DocReader, p: Element, from?: number, to?: number): string =>
  drawnText(doc, p, from, to).replaceAll(objectCharacter, '')
