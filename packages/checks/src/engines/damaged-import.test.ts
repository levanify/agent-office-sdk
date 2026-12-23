import { isRefusal, type RawEdit, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { documents } from '@office/doc'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'u_1',
      ids: { next: () => 'item' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const cases = [
  {
    ending: 'xlsx',
    open: workbooks,
    edit: { edit: 'setCells', at: 'Sheet1!A1', values: [[1]] },
    path: 'xl/styles.xml',
    good: 'patternType="gray125"',
    bad: 'patternType="striped"',
  },
  {
    ending: 'pptx',
    open: decks,
    edit: { edit: 'addSlide', layout: 'Blank', where: 'end' },
    path: 'ppt/presentation.xml',
    good: /<p:sldId id="\d+"/,
    bad: '<p:sldId id="first"',
  },
  {
    ending: 'docx',
    open: documents,
    edit: { edit: 'addComment', at: 'paragraph 1', text: 'Check' },
    path: 'word/comments.xml',
    good: /w:id="\d+"/,
    bad: 'w:id="-5"',
  },
] as const satisfies readonly { readonly edit: RawEdit; readonly [field: string]: unknown }[]
it.each(cases)('F04 refuses a damaged $ending with a value outside its format as an answer and never as an exception [cap:SH-73] [cap:SL-56] [cap:DO-67]', ({
  ending,
  open,
  edit,
  path,
  good,
  bad,
}) => {
  const file = open.create('Plan', host())
  try {
    done(file.edit([edit]))
    const pack = OfficePackage.open(done(file.exportOffice()).bytes),
      text = pack.text(path) ?? ''
    expect(text).toMatch(good)
    pack.setBytes(path, new TextEncoder().encode(text.replace(good, bad)))
    expect(open.importOffice(pack.save(), 'Plan.' + ending, host())).toMatchObject({
      refused: 'invalid',
      message: expect.stringMatching(/could not read this file/),
    })
  } finally {
    file.dispose()
  }
})
