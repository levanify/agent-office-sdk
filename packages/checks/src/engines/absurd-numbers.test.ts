import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { numberText as inDocuments } from '../../../doc/src/model/number-text.ts'
import { numberText as onSlides } from '../../../deck/src/layout/numbering.ts'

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
])('F03 reads and edits a document with %s five billion columns without making room for them [cap:DO-30]', (_, plain, absurd) => {
  const session = documents.create('Plan', host())
  done(session.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ table: { content: [['Cost', 'Price']] } }] }]))
  const pack = OfficePackage.open(done(session.exportOffice()).bytes),
    path = 'word/document.xml',
    text = (pack.text(path) ?? '').replaceAll(/<w:(tc|tr)Pr>.*?<\/w:\1Pr>/g, '')
  expect(text).toContain(plain)
  pack.setBytes(path, new TextEncoder().encode(text.replace(plain, absurd)))
  const opened = done(documents.importOffice(pack.save(), 'Plan.docx', host()))
  expect(JSON.stringify(done(opened.read()))).toContain('Price')
  done(opened.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Total' }] }]))
  expect(done(opened.exportOffice()).bytes.length).toBeGreaterThan(0)
})
it('F03 writes the number itself where a list counts in letters or Roman numerals beyond any list [cap:DO-12] [cap:SL-12]', () => {
  expect(inDocuments(28, 'lowerLetter')).toBe('bb')
  expect(inDocuments(100_000_000, 'lowerLetter')).toBe('100000000')
  expect(inDocuments(100_000_000, 'upperLetter')).toBe('100000000')
  expect(onSlides('romanUcPeriod', 1999).text).toBe('MCMXCIX.')
  expect(onSlides('romanLcPeriod', 100_000_000).text).toBe('100000000.')
})
