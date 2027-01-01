import { Schema } from 'effect'
import { Recorded, type RawEdit } from '@office/core'
import { doc, readDocument, writeDocument } from '@office/doc'
import { OfficePackage, everyElement, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { contextFrom, did, openedFrom, settling, type OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'

const initial = () =>
  doc.save(
    readDocument(
      documentWith(
        '<w:p><w:bookmarkStart w:id="1" w:name="Sales"/><w:r><w:t>12</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' +
          '<w:p><w:r><w:t>Ref</w:t></w:r><w:fldSimple w:instr=" REF Sales "><w:r><w:t>9</w:t></w:r></w:fldSimple></w:p>',
      ),
      'Sales',
    ).doc,
  )
const update = { edit: 'updateWordFields', at: 'paragraph 2', instructions: ['REF'] } as const
function saved(file: OpenDocument) {
  const xml = OfficePackage.open(writeDocument(file.reader).bytes).xml('word/document.xml')
  if (xml === undefined) throw Error('Missing document')
  return [...everyElement(xml)].filter((e) => e.name === 'w:fldSimple').map((e) => textOf(e))
}
function transaction(bytes: Uint8Array, edit: RawEdit) {
  return Schema.decodeUnknownSync(Recorded)(
    JSON.parse(JSON.stringify(did(openedFrom(bytes), [edit], contextFrom('t')))),
  )
}
it('W09 A05 accepts a saved explicit field update and inverse without reverting refreshed answers on unrelated style replay [cap:DO-51] [cap:CMD-DOCUMENT-UPDATE-WORD-FIELDS]', () => {
  const start = initial(),
    fresh = transaction(start, update),
    file = openedFrom(start)
  const style = transaction(start, { edit: 'setParagraphStyle', at: ['paragraph 2'], style: { align: 'centre' } })
  const replay = file.accept(fresh.edits, settling)
  expect(replay).not.toHaveProperty('refusal')
  expect(saved(file)).toEqual(['12'])
  const changed = file.save()
  const reopened = openedFrom(changed)
  const undo = reopened.accept(fresh.undo, settling, {}, 'undo', [fresh.resultsBefore])
  expect(undo).not.toHaveProperty('refusal')
  expect(reopened.save()).toEqual(start)
  const again = reopened.accept(fresh.edits, settling)
  expect(again).not.toHaveProperty('refusal')
  expect(reopened.save()).toEqual(changed)
  expect(reopened.accept(style.edits, settling)).not.toHaveProperty('refusal')
  expect(saved(reopened)).toEqual(['12'])
  expect(reopened.accept(style.undo, settling, {}, 'undo', [style.resultsBefore])).not.toHaveProperty('refusal')
  expect(saved(reopened)).toEqual(['12'])
})
it('W09 A05 refuses a prepared field refresh after its bookmarked dependency changes [cap:DO-51] [cap:CMD-DOCUMENT-UPDATE-WORD-FIELDS]', () => {
  const start = initial(),
    prepared = transaction(start, update),
    file = openedFrom(start)
  did(file, [{ edit: 'setText', at: 'paragraph 1', text: '15' }], contextFrom('x'))
  const before = file.save()
  expect(file.accept(prepared.edits, settling)).toMatchObject({ refusal: { refused: 'changed_since' } })
  expect(file.save()).toEqual(before)
})
