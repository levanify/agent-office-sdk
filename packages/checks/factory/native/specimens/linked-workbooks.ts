import { Schema } from 'effect'
import { Address, Amount, ArtifactId } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { good, host, type Specimen, workbook } from '../specimen.ts'
import { cells } from './cells.ts'

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  main = 'xl/workbook.xml',
  link = 'xl/externalLinks/externalLink1.xml'
const bytesOf = (text: string): Uint8Array => new TextEncoder().encode(text)
function changed(pack: OfficePackage, path: string, from: string, to: string): void {
  const text = pack.text(path)
  if (text?.includes(from) !== true) throw new Error('The workbook does not hold ' + from)
  pack.setBytes(path, bytesOf(text.replace(from, to)))
}
function reading(stored: number): Uint8Array {
  const pack = OfficePackage.open(workbook([cells('Sheet1!A1', [['=123*1'], ['=A1+1']])])),
    path = pack.paths.find((one) => pack.text(one)?.includes('<f>123*1</f>') === true) ?? 'no sheet'
  changed(pack, path, '<f>123*1</f><v>123</v>', '<f>[1]Plan!B2</f><v>' + stored + '</v>')
  changed(pack, path, '<v>124</v>', '<v>' + (stored + 1) + '</v>')
  pack.setBytes(
    link,
    bytesOf(
      `<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${office}"><externalBook r:id="rId1"><sheetNames><sheetName val="Plan"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="2"><cell r="B2"><v>${stored}</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>`,
    ),
    'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml',
  )
  pack.relate(link, office + '/externalLinkPath', 'Budget.xlsx', true)
  const id = pack.relate(main, office + '/externalLink', link)
  changed(
    pack,
    main,
    '</sheets>',
    `</sheets><externalReferences><externalReference r:id="${id}"/></externalReferences>`,
  )
  const book = good(workbooks.importOffice(pack.save(), 'Reads another.xlsx', host()))
  try {
    good(book.edit([cells('Sheet1!A3', [['=A1*2']])]))
    return good(book.exportOffice()).bytes
  } finally {
    book.dispose()
  }
}
function refreshed(): Uint8Array {
  let revision = 1
  const context = shelfContext((artifact, address) => ({
    artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
    address: Schema.decodeUnknownSync(Address)(address),
    revision,
    mark: 'v' + revision,
    old: false,
    rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(revision * 21) }]],
    shown: [[String(revision * 21)]],
    format: undefined,
  }))
  const book = workbooks.create('Specimen', { context: () => context })
  try {
    good(
      book.edit([
        { edit: 'linkTo', at: 'Sheet1!A1', artifact: 'a_budget', address: 'Plan!B2' },
        cells('Sheet1!A2', [['=A1+1']]),
      ]),
    )
    revision = 2
    good(book.edit([{ edit: 'updateLinks', links: 'all' }]))
    return good(book.exportOffice()).bytes
  } finally {
    book.dispose()
  }
}
export const linkedWorkbooks: readonly Specimen[] = [
  {
    name: 'reads-another-workbook',
    program: 'Excel',
    make: () => reading(7),
    claims: [
      {
        line: 'S22',
        caps: ['SH-47'],
        did: 'a cell reads a workbook that is not there, keeps the answer stored in the file, and other cells calculate from it',
        file: {
          'outside links': 1,
          'Sheet1!A1 formula in file': '=[1]Plan!B2',
          'Sheet1!A1 value': 7,
          'Sheet1!A2 value': 8,
          'Sheet1!A3 value': 14,
        },
      },
    ],
  },
  {
    name: 'link-after-a-refresh',
    program: 'Excel',
    make: refreshed,
    claims: [
      {
        line: 'L04',
        caps: ['SH-47'],
        did: 'the answers of a linked workbook after a refresh are stored in the file as plain numbers, and Excel calculates from the new number. Excel does not refresh the link itself',
        file: { 'Sheet1!A1 value': 42, 'Sheet1!A2 value': 43 },
      },
    ],
  },
]
