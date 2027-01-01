import { Effect } from 'effect'
import type { FontBook } from '@office/draw'
import type { OpenerOf } from '../connection/connection.ts'
import type { Extension } from '../connection/library.ts'
import { openerOf } from './opening.ts'
import { partOf, together } from './part-of.ts'
import type { Work } from '../connection/page-runner.ts'

export const pdfOpener = (fonts: Work<FontBook>): Work<OpenerOf<Extension>> =>
  Effect.map(
    Effect.all([partOf(() => import('@office/pdf')), partOf(() => import('@office/pdf/editor')), fonts], together),
    ([{ pdfEngine }, { PdfEditor }, loaded]) => openerOf(pdfEngine, PdfEditor, loaded, () => []),
  )
