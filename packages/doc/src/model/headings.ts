import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'

export interface Heading { readonly block: BlockId; readonly text: string; readonly level: number; readonly above: readonly string[]; readonly label: string }
export function headingsOf(doc: DocReader): readonly Heading[] {
  const out: Heading[] = [], open: Heading[] = []
  for (const b of doc.blocks) {
    if (b.kind !== 'paragraph') continue
    const level = doc.formatting.paragraph(b.element).outline
    if (level === undefined) continue
    const text = doc.inline(b.element).text.replaceAll(/[\s\uFFFC]+/g, ' ').trim()
    if (text === '') continue
    while ((open.at(-1)?.level ?? -1) >= level) open.pop()
    const heading = { block: b.id, text, level, above: open.map((h) => h.text), label: doc.label(b.id)?.text ?? '' }
    out.push(heading)
    open.push(heading)
  }
  return out
}
export const headingPath = (all: readonly Heading[], h: Heading): string => {
  const path = [...h.above, h.text].join(' > '), plain = path.toLowerCase()
  return all.some((x) => x !== h && [...x.above, x.text].join(' > ').toLowerCase() === plain) || /^(paragraph|table|section|picture|chart|footnote)\s+\d/i.test(path) ? h.block : path
}
