import { element, type Element } from '@office/ooxml'
import { filled } from '../model/content-blocks.ts'
import type { DocReader } from '../model/doc.ts'
import type { BlockId } from '../model/ids.ts'
import { withTextStyle, type TextStyleInput } from '../model/style-input.ts'
import { cleanText, lookAt, replacedText } from '../model/text-changes.ts'

export interface Typing { readonly block: BlockId; readonly from: number; readonly to: number; readonly text: string; readonly style?: TextStyleInput | undefined }
export interface Typed { readonly from: Element; readonly to: Element }
export function typedIn(doc: DocReader, { block, from, to, text, style }: Typing): Typed | undefined {
  const p = doc.find(block)
  if (p?.name !== 'w:p') return undefined
  const { length } = doc.inline(p).text, start = Math.min(from, length), end = Math.max(start, Math.min(to, length)), under = lookAt(p, start, end > start)
  const look = style === undefined ? under : filled(withTextStyle(under ?? element('w:rPr'), style, doc.formatting.sheet.theme))
  return { from: p, to: replacedText(p, start, end, cleanText(text).replaceAll('\n', '\v'), look) }
}
