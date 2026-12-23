import { doc, documents } from '@office/doc'
import { LocalSession, isRefusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage, child, everyElement, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documentWith } from './tracked-document.ts'
import type { Refusal } from '@office/core'
function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
const host = { context: shelfContext }
function example(rich: boolean) {
  const source = documentWith(
    `<w:p><w:r><w:t>Budget</w:t></w:r><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1270000" cy="635000"/><wp:docPr id="5" name="Box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Initial</w:t></w:r>${rich ? '<w:r><w:t>More</w:t></w:r>' : ''}</w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
  )
  const file = good(documents.importOffice(source, 'Box.docx', host))
  return new LocalSession(doc, good(file.save()), host)
}
it('W01 updates the text of a Word text box without losing formatting or flattening mixed runs [cap:CMD-DOCUMENT-DRAWING] [cap:DO-39]', () => {
  const session = example(false)
  const update = { edit: 'drawing', at: 'picture 1', change: { kind: 'text', text: 'Plan & Cost' } }
  expect(isRefusal(session.applyBatch([update]))).toBe(false)
  const file = good(documents.open(good(session.save()), host))
  expect(
    good(file.read({ what: 'object', place: 'picture 1' })).objects?.find((o) => o.kind === 'picture'),
  ).toMatchObject({ documentDrawing: { kind: 'textBox', text: 'Plan & Cost' } })
  const root = OfficePackage.open(good(file.exportOffice()).bytes).xml('word/document.xml')
  if (!root) throw Error('Missing document')
  const tags = [...everyElement(root)]
  expect(tags.filter((e) => e.name === 'w:t').map((e) => textOf(e))).toEqual(['Budget', 'Plan & Cost'])
  expect(tags.filter((e) => e.name === 'w:b')).toHaveLength(1)
  expect(
    child(
      tags.find((e) => e.name === 'wp:inline'),
      'wp:docPr',
    )?.attributes['id'],
  ).toBe('5')
  const rich = example(true),
    before = good(rich.save())
  expect(rich.applyBatch([update])).toHaveProperty('refused', 'unsupported')
  expect(good(rich.save())).toEqual(before)
})
