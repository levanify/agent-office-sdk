import type { FontBook } from '@office/draw'
import type { OpenerOf } from '../connection/connection.ts'
import type { Extension } from '../connection/library.ts'
import { openerOf } from './opening.ts'
import { partOf } from './part-of.ts'

export async function pdfOpener(fonts: () => Promise<FontBook>): Promise<OpenerOf<Extension>> {
  const [{ pdfEngine }, { PdfEditor }, loaded] = await Promise.all([
    partOf(import('@office/pdf')),
    partOf(import('@office/pdf/editor')),
    fonts(),
  ])
  return openerOf(pdfEngine, PdfEditor, loaded, () => [])
}
