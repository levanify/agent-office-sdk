import { shelfContext } from '@office/draw'
import { openPdf } from '@office/pdf'
import { storyPdf } from './story-pdf.cases.ts'
import { good } from './test-office.ts'

export function pageStory() {
  const draft = good(good(openPdf(storyPdf())).edit('editor', shelfContext()))
  const result = draft.setTextBox({
    revision: 0,
    page: 1,
    box: { x: 12, y: 10, width: 30, height: 22 },
    size: 10,
    text: 'Alpha\nBeta',
  })
  if (typeof result !== 'number') throw Error(result.message)
  return Buffer.from(good(draft.save()))
}
