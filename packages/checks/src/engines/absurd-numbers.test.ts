import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'

function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-23T13:00:00.000Z',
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
it.each([
  ['a cell across', '<w:tc>', '<w:tc><w:tcPr><w:gridSpan w:val="5000000000"/></w:tcPr>'],
  ['a row after', '<w:tr>', '<w:tr><w:trPr><w:gridBefore w:val="5000000000"/></w:trPr>'],
])(
  'F03 reads and edits a document with %s five billion columns without making room for them [cap:DO-30]',
  (_, plain, absurd) => {
    const session = documents.create('Plan', host())
    done(
      session.edit([
        {
          edit: 'insertBlocks',
          where: 'end',
          blocks: [{ table: { headingRows: 0, totalRow: false, content: [['Cost', 'Price']] } }],
        },
      ]),
    )
    const pack = OfficePackage.open(done(session.exportOffice()).bytes),
      path = 'word/document.xml',
      text = (pack.text(path) ?? '').replaceAll(/<w:(tc|tr)Pr>.*?<\/w:\1Pr>/g, '')
    expect(text).toContain(plain)
    pack.setBytes(path, new TextEncoder().encode(text.replace(plain, absurd)))
    const opened = done(documents.importOffice(pack.save(), 'Plan.docx', host()))
    expect(JSON.stringify(done(opened.read()))).toContain('Price')
    done(opened.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Total' }] }]))
    expect(done(opened.exportOffice()).bytes.length).toBeGreaterThan(0)
  },
)
