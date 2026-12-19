import { describe, expect, it } from 'vitest'
import { writeXml } from '@office/ooxml'
import { numbersStand, withoutNumbers } from './numbers-stand.ts'
import { openedFrom, type OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'
import { doc, readDocument } from '@office/doc'

const mark = (kind: string): string => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`, caption = (number: string, name = 'Figure'): string => `<w:p><w:r><w:t>${name} </w:t></w:r>${mark('begin')}<w:r><w:instrText> SEQ ${name} \\* ARABIC </w:instrText></w:r>${mark('separate')}<w:r><w:t>${number}</w:t></w:r>${mark('end')}</w:p>`
const file = (body: string): OpenDocument => openedFrom(doc.save(readDocument(documentWith(body), 'Numbers').doc))

describe('the check that numbers count on', () => {
  it('W09 finds a number that is left out or comes twice, and counts each name for itself', () => {
    expect([['1', '2', '3'], ['1', '3'], ['1', '1'], ['2', '1']].map((all) => numbersStand(file(all.map((n) => caption(n)).join(''))))).toEqual([true, false, false, false])
    expect(numbersStand(file(caption('1') + caption('1', 'Table') + caption('2')))).toBe(true)
  })
  it('W09 compares two documents without their numbers, and with all other words', () => {
    const seen = (body: string): string => writeXml(withoutNumbers(file(body).reader.body.container), false)
    expect([seen(caption('1')) === seen(caption('7')), seen(caption('1')) === seen(caption('1', 'Table'))]).toEqual([true, false])
  })
})
