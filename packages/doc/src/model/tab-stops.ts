import type { Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { finishedParagraph, sameTabPosition, type TabStop } from './paragraph-format.ts'
import type { ParagraphStyleInput } from './style-input.ts'

export const tabLeaders = ['dot', 'hyphen', 'underscore', 'heavy', 'middleDot'] as const

export function stopsInput(
  doc: DocReader,
  paragraph: Element,
  wanted: readonly TabStop[],
): NonNullable<ParagraphStyleInput['tabs']> {
  const { formatting } = doc,
    inherited = finishedParagraph(formatting.styleLayer(formatting.styleOf(paragraph))).tabs
  return [
    ...inherited
      .filter((old) => !wanted.some((stop) => sameTabPosition(stop.at, old.at)))
      .map(({ at }) => ({ at, align: 'clear' as const })),
    ...wanted.map(({ at, kind, leader }) => {
      const sign = tabLeaders.find((one) => one === leader)
      return kind === 'bar' ? { at, align: kind } : { at, align: kind, ...(sign === undefined ? {} : { leader: sign }) }
    }),
  ]
}
