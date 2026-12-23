import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documentWith } from './tracked-document.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const run = (text: string) => '<w:r><w:t xml:space="preserve">' + text + '</w:t></w:r>'
const tagged = (tag: string, text: string) =>
  '<w:sdt><w:sdtPr><w:tag w:val="ao-' +
  tag +
  '"/><w:text/></w:sdtPr><w:sdtContent>' +
  run(text) +
  '</w:sdtContent></w:sdt>'
const cite =
  '<w:p>' +
  run('Before') +
  tagged('cite-report', ' [report]') +
  '<w:hyperlink w:anchor="Appendix">' +
  run(' appendix') +
  '</w:hyperlink>' +
  run(' after.') +
  '</w:p>'
const references = '<w:p>' + tagged('references', 'References') + '</w:p>'
const line =
  '<w:p>' + tagged('source-report', '[report] A. Ng. (2019). Earlier. Edition.') + run(' Annotation.') + '</w:p>'
const remove = { edit: 'setBibliographySource', key: 'report', remove: true } as const
const full = { key: 'report', title: 'Earlier. Edition.', author: 'A. Ng.', year: 2019, style: 'key' } as const
const update = { edit: 'setBibliographySource', ...full } as const
const open = (copies: number) =>
  done(
    documents.importOffice(documentWith(cite + references + line.repeat(copies)), 'Legacy.docx', {
      context: shelfContext,
    }),
  )

it('W01 L05 upgrades only explicit legacy details and keeps neighboring Word links and annotations during removal [cap:DO-49] [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]', () => {
  const doc = open(1)
  try {
    const before = done(doc.read()).text
    expect(before?.[0]?.citations).toEqual(['report'])
    expect(before?.[2]?.publications).toEqual([{ key: 'report', legacy: true }])
    done(doc.edit([update]))
    expect(done(doc.read()).text?.[2]?.publications).toEqual([full])
    done(doc.undo())
    expect(done(doc.read()).text).toEqual(before)
    done(doc.edit([remove]))
    expect(done(doc.read()).text?.map((t) => t.text)).toEqual(['Before appendix after.', ' Annotation.'])
    const xml = OfficePackage.open(done(doc.exportOffice()).bytes).xml('word/document.xml')
    if (xml === undefined) throw Error('Expected Word document')
    expect(
      [...everyElement(xml)].filter((e) => e.name === 'w:hyperlink').map((e) => [e.attributes['w:anchor'], textOf(e)]),
    ).toEqual([['Appendix', ' appendix']])
    done(doc.undo())
    expect(done(doc.read()).text).toEqual(before)
  } finally {
    doc.dispose()
  }
})
it('W01 L05 rejects conflicting legacy keys without removing a record or silently choosing a publication [cap:DO-49] [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]', () => {
  const doc = open(2)
  try {
    const before = done(doc.read()).text,
      revision = doc.revision
    expect(doc.edit([update])).toHaveProperty('refused', 'invalid')
    expect(doc.edit([remove])).toHaveProperty('refused', 'invalid')
    expect(doc.revision).toBe(revision)
    expect(done(doc.read()).text).toEqual(before)
  } finally {
    doc.dispose()
  }
})
