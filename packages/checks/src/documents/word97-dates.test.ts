import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { exchangedDocument } from './exchanged-document.ts'

function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
const open = (bytes: Uint8Array, name: string) => value(documents.importOffice(bytes, name, { context: shelfContext }))
function datesAfterCopy(created: string, modified: string): readonly (string | undefined)[] {
  const pack = OfficePackage.open(exchangedDocument())
  pack.setBytes(
    'docProps/core.xml',
    bytesOfText(
      `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>Ana</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${created}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${modified}</dcterms:modified></cp:coreProperties>`,
    ),
  )
  const session = open(pack.save(), 'Exchange.docx')
  try {
    const back = open(value(session.exportAs('doc')).bytes, 'Copy.doc')
    try {
      const core = textOfBytes(
        OfficePackage.open(value(back.exportOffice()).bytes).bytes('docProps/core.xml') ?? new Uint8Array(),
      )
      return ['created', 'modified'].map((name) => new RegExp(`<dcterms:${name}[^>]*>([^<]*)<`).exec(core)?.[1])
    } finally {
      back.dispose()
    }
  } finally {
    session.dispose()
  }
}

it('F01 F05 reads the dates of a document the same way in every time zone for its Word 97 copy [cap:DO-69]', () => {
  const zone = process.env['TZ']
  try {
    for (const place of ['Asia/Singapore', 'America/New_York', 'UTC']) {
      process.env['TZ'] = place
      expect(datesAfterCopy('2026-11-03T09:00:01', '2026-11-04T01:30:00+08:00'), place).toEqual([
        '2026-11-03T09:00:01Z',
        '2026-11-03T17:30:00Z',
      ])
      expect(datesAfterCopy('2026-11-03', '2026-02-30T09:00:00Z'), place).toEqual(['2026-11-03T00:00:00Z', undefined])
    }
  } finally {
    if (zone === undefined) delete process.env['TZ']
    else process.env['TZ'] = zone
  }
})
