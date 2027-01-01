import { isRefusal, type Refusal } from '@office/core'
import { deckFrom, readDeck, readOffice as deckArrives } from '@office/deck'
import { documentFrom, readDocument, readOffice as documentArrives } from '@office/doc'
import { BrokenXml, bytesOfText, NotAnOfficeFile, packFiles, type Damage } from '@office/ooxml'
import { arrive, readWorkbook, workbookFrom } from '@office/sheet'
import { Result } from 'effect'
import { describe, expect, it } from 'vitest'

const about = { title: 'Plan', zone: 'UTC' },
  relations = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const kinds: readonly {
  readonly main: string
  readonly root: string
  readonly type: string
  readonly name: string
  readonly from: (bytes: Uint8Array) => Result.Result<unknown, Damage>
  readonly read: (bytes: Uint8Array) => unknown
  readonly arrives: (bytes: Uint8Array, name: string) => object | Refusal
}[] = [
  {
    main: 'xl/workbook.xml',
    root: '<workbook><sheets>',
    type: 'spreadsheetml.sheet',
    name: 'Q3.xlsx',
    from: (bytes) => workbookFrom(bytes, about),
    read: (bytes) => readWorkbook(bytes, about),
    arrives: arrive,
  },
  {
    main: 'ppt/presentation.xml',
    root: '<p:presentation><p:sldIdLst>',
    type: 'presentationml.presentation',
    name: 'Q3.pptx',
    from: deckFrom,
    read: readDeck,
    arrives: deckArrives,
  },
  {
    main: 'word/document.xml',
    root: '<w:document><w:body>',
    type: 'wordprocessingml.document',
    name: 'Q3.docx',
    from: (bytes) => documentFrom(bytes, 'Plan'),
    read: (bytes) => readDocument(bytes, 'Plan'),
    arrives: documentArrives,
  },
]
const cutOff = ({ main, root, type }: Pick<(typeof kinds)[number], 'main' | 'root' | 'type'>): Uint8Array =>
  packFiles(
    [
      [
        '[Content_Types].xml',
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/${main}" ContentType="application/vnd.openxmlformats-officedocument.${type}.main+xml"/></Types>`,
      ],
      [
        '_rels/.rels',
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${relations}/officeDocument" Target="${main}"/></Relationships>`,
      ],
      [main, root],
    ].map(([path = '', text = '']) => ({ path, bytes: bytesOfText(text), squeeze: false })),
  )
const wrong = (read: Result.Result<unknown, Damage>): Damage | undefined =>
  Result.match(read, { onSuccess: () => undefined, onFailure: (problem) => problem })

describe('a damaged file', () => {
  it.each(kinds)(
    'F09 is damage as a result for $name, and the older function throws it [cap:SH-73] [cap:DO-67] [cap:SL-55]',
    ({ from, read, ...file }) => {
      const other = bytesOfText('hello')
      expect(wrong(from(other))).toEqual(new NotAnOfficeFile({ message: 'This is not an Office file' }))
      expect(() => read(other)).toThrow(NotAnOfficeFile)
      expect(wrong(from(cutOff(file)))).toEqual(new BrokenXml({ message: 'The file ends too early' }))
      expect(() => read(cutOff(file))).toThrow(BrokenXml)
    },
  )
  it.each(kinds)(
    'F09 is refused as $name with its name and the reason [cap:SH-73] [cap:DO-67] [cap:SL-55]',
    ({ name, arrives, ...file }) => {
      const said = (bytes: Uint8Array): unknown => {
        const given = arrives(bytes, name)
        return isRefusal(given) ? [given.refused, given.message] : 'read'
      }
      expect(said(bytesOfText('hello'))).toEqual(['invalid', 'This is not an Office file'])
      expect(said(cutOff(file))).toEqual([
        'invalid',
        `${name} is damaged, so we cannot read it. The file ends too early`,
      ])
    },
  )
})
