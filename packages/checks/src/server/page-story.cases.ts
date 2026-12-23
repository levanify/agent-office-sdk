import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { openPdf } from '@office/pdf'

function made<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
export function pageStory(blank: Uint8Array) {
  const draft = made(made(openPdf(blank)).edit('editor', shelfContext()))
  const result = draft.setTextBox({
    revision: 0,
    page: 1,
    box: { x: 12, y: 10, width: 30, height: 22 },
    size: 10,
    text: 'Alpha\nBeta',
  })
  if (typeof result !== 'number') throw Error(result.message)
  return Buffer.from(made(draft.save()))
}
