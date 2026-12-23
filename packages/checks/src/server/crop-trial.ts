import { shelfContext } from '@office/draw'
import { openPdf } from '@office/pdf'
import { good } from './test-office.ts'
import { placedPdf } from './placed-pdf.cases.ts'
export function cropTrial() {
  const reader = good(openPdf(placedPdf()))
  const scan = good(reader.render({ page: 1 }))
    .media.values()
    .next().value?.bytes
  if (scan === undefined) throw Error('Missing shared scan')
  const draft = good(reader.edit('editor', { ...shelfContext(), upload: () => scan }))
  const placed = draft.insertImage({
    id: 'i_C',
    page: 1,
    asset: 'trial',
    box: { x: 50, y: 20, width: 36, height: 48 },
    revision: 0,
  })
  if (typeof placed !== 'number') throw Error(placed.message)
  return good(draft.save())
}
