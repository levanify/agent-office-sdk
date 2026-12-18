import type { Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { objectCharacter } from './inline.ts'

export const drawnWords = (doc: DocReader, p: Element, from = 0, to = Number.MAX_SAFE_INTEGER): string => doc.inline(p).pieces
  .filter((x) => x.deleted === undefined && x.to > from && x.from < to && (x.run === undefined || !doc.formatting.run(x.run, p).hidden))
  .map((x) => x.text.slice(Math.max(0, from - x.from), to - x.from)).join('').replaceAll(objectCharacter, '')
