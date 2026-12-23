import { unzipSync } from 'fflate'
import { expect, it } from 'vitest'
import { bytesOfText } from '../xml/encoding.ts'
import { checkPackage } from '../check/check-package.ts'
import { copyRecordIn, withCopyRecord } from './copy-record.ts'
import { OfficePackage } from './office-package.ts'

const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',
  custom = 'application/vnd.openxmlformats-officedocument.custom-properties+xml'
const workbook = (extra: Readonly<Record<string, string>> = {}, relation = '', declared = ''): Uint8Array =>
  new OfficePackage(
    new Map(
      Object.entries({
        '[Content_Types].xml': `${head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>${declared}</Types>`,
        '_rels/.rels': `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>${relation}</Relationships>`,
        'xl/workbook.xml': `${head}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="One" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        'xl/_rels/workbook.xml.rels': `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
        'xl/worksheets/sheet1.xml': `${head}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`,
        ...extra,
      }).map(([path, text]) => [path, bytesOfText(text)]),
    ),
  ).save()

it('F11 a copy says which one it is, and the rest of the file stays as it was', () => {
  const before = workbook(),
    after = withCopyRecord(before, 'g_0123456789abcdef'),
    was = OfficePackage.open(before),
    now = OfficePackage.open(after)
  expect(copyRecordIn(before)).toBeUndefined()
  expect(copyRecordIn(after)).toBe('g_0123456789abcdef')
  expect(checkPackage(now)).toEqual([])
  for (const path of was.paths)
    if (!['[Content_Types].xml', '_rels/.rels'].includes(path)) expect(now.bytes(path)).toEqual(was.bytes(path))
})
it('F11 the properties that a person gave the file stay, and a second download changes only ours', () => {
  const person =
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="7" name="Reviewer"><vt:lpwstr>Ana</vt:lpwstr></property></Properties>'
  const before = workbook(
    { 'docProps/own.xml': person },
    '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/own.xml"/>',
    `<Override PartName="/docProps/own.xml" ContentType="${custom}"/>`,
  )
  const twice = withCopyRecord(withCopyRecord(before, 'g_0123456789abcdef'), 'g_fedcba9876543210'),
    text = OfficePackage.open(twice).text('docProps/own.xml') ?? ''
  expect(copyRecordIn(twice)).toBe('g_fedcba9876543210')
  expect(text).toContain('Ana')
  expect(text).not.toContain('0123456789abcdef')
  expect(checkPackage(OfficePackage.open(twice))).toEqual([])
})
it('T15 a damaged file, a file without the mark and a mark that somebody made up all say nothing', () => {
  expect(copyRecordIn(bytesOfText('This is no Office file'))).toBeUndefined()
  expect(copyRecordIn(withCopyRecord(workbook(), 'g_0123456789abcdef').subarray(0, 900))).toBeUndefined()
  expect(copyRecordIn(withCopyRecord(workbook(), "g_1' or true --"))).toBeUndefined()
})
it('F11 a file with a very long list of its parts keeps the whole list', () => {
  const many = Array.from(
    { length: 9_000 },
    (_, i) =>
      `<Override PartName="/xl/media/a-part-that-has-a-rather-long-name-${i}.bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>`,
  ).join('')
  const before = workbook({}, '', many),
    after = OfficePackage.open(withCopyRecord(before, 'g_0123456789abcdef')),
    was = OfficePackage.open(before)
  expect(was.text('[Content_Types].xml')?.length).toBeGreaterThan(1_000_000)
  expect(after.contentType('xl/workbook.xml')).toBe(was.contentType('xl/workbook.xml'))
  expect(after.text('[Content_Types].xml')).toContain('long-name-8999.bin')
})
it('T15 a copy leaves out parts whose names lead out of the folder that it is unpacked in', () => {
  const before = workbook({ '../../evil.txt': 'x', 'xl\\..\\..\\worse.txt': 'x', 'xl/kept..xml': '<a/>' }),
    names = Object.keys(unzipSync(withCopyRecord(before, 'g_0123456789abcdef')))
  expect(Object.keys(unzipSync(before))).toContain('../../evil.txt')
  expect(names.filter((name) => name.split(/[\\/]/).includes('..'))).toEqual([])
  expect(names).toContain('xl/kept..xml')
})
