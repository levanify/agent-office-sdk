import { elementsOf } from '@office/ooxml'
import { textOfBlock } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { readBlockId } from '../model/ids.ts'

export function noteText(doc: DocReader, note: string): string {
  const id = readBlockId(note), e = id === undefined ? undefined : doc.find(id)
  return e === undefined ? '' : elementsOf(e).map((p) => textOfBlock(doc, p)).join('\n').replaceAll('\uFFFC', '').trim()
}
