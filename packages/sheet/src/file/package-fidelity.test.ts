import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { formulaAt, madeFile, opened, put, valueAt } from './made-file.ts'
import { leaveAsOffice } from './office-file.ts'
import type { Copy } from './what-leaves.ts'

const project = 'xl/projects/opaque.bin'
const companion = 'xl/projects/extra.bin'
const secret = 'xl/custom/ClientName.bin'
const sheet = { rows: '<row r="1"><c r="A1"><v>7</v></c><c r="B1"><f>A1*2</f><v>14</v></c></row>' }
const projectType = 'application/vnd.ms-office.vbaProject'
const relation = (name: string, file: string) =>
  '<Relationship Id="' +
  name +
  '" Type="http://schemas.microsoft.com/office/2006/relationships/' +
  name +
  '" Target="' +
  file +
  '"/>'
function imported() {
  return madeFile({
    sheets: [sheet],
    workbook: {
      type: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
      relations: relation('vbaProject', 'projects/opaque.bin') + relation('vendorData', 'custom/ClientName.bin'),
    },
    types: [project, companion, secret]
      .map(
        (path) =>
          '<Override PartName="/' +
          path +
          '" ContentType="' +
          (path === project ? projectType : 'application/octet-stream') +
          '"/>',
      )
      .join(''),
    parts: {
      [project]: Uint8Array.of(9, 3, 1, 5),
      [companion]: Uint8Array.of(8, 0, 2),
      'xl/projects/_rels/opaque.bin.rels': relation('vbaProjectSignature', 'extra.bin'),
      [secret]: Uint8Array.of(7, 2, 1),
    },
  })
}
function copy(bytes: Uint8Array, mode: Copy, value: number) {
  const book = opened(bytes)
  put(book, 'C1', { typed: value })
  const result = leaveAsOffice(book, mode, '2026-12-19T00:00:00Z')
  if (isRefusal(result)) throw Error(result.message)
  return result
}
it('F05 keeps opaque workbook projects and companions across two saves and reports the byte comparison [cap:SH-77]', () => {
  let source = imported()
  for (const n of [23, 49]) {
    const out = copy(source, 'full', n)
    const inspected = OfficePackage.open(out.bytes)
    expect(out.ending).toBe('xlsm')
    expect(inspected.contentType(project)).toBe(projectType)
    expect(inspected.relations('xl/workbook.xml').some((r) => r.target === project && !r.external)).toBe(true)
    expect(inspected.relations(project).some((r) => r.target === companion && !r.external)).toBe(true)
    expect(inspected.bytes(project)).toEqual(Uint8Array.of(9, 3, 1, 5))
    expect(inspected.bytes(companion)).toEqual(Uint8Array.of(8, 0, 2))
    expect(valueAt(opened(out.bytes), 'C1')).toBe(n)
    expect(out).toMatchObject({
      notes: ['VBA project 1 and its linked parts were preserved byte for byte. No macros were run.'],
    })
    source = out.bytes
  }
})
it('F05 reports removal of opaque workbook projects and other objects without revealing their names [cap:SH-77] [cap:SH-73]', () => {
  const modes: readonly Copy[] = ['clean', 'numbers']
  for (const mode of modes) {
    const out = copy(imported(), mode, 15)
    const inspected = OfficePackage.open(out.bytes)
    expect(out.ending).toBe('xlsx')
    for (const path of [project, companion, secret]) expect(inspected.has(path)).toBe(false)
    expect(inspected.relations('xl/workbook.xml').some((r) => r.type.endsWith('/vbaProject'))).toBe(false)
    expect(out).toMatchObject({
      notes: ['VBA project 1 was omitted from this copy.', 'Unrecognized workbook part 1 was omitted from this copy.'],
    })
  }
})
it('F05 keeps unrecognized parts, formulas and cell values after an edit and avoids spurious warnings [cap:SH-73]', () => {
  const out = copy(imported(), 'full', 35)
  expect(OfficePackage.open(out.bytes).bytes(secret)).toEqual(Uint8Array.of(7, 2, 1))
  const back = opened(out.bytes)
  expect([valueAt(back, 'C1'), formulaAt(back, 'B1'), valueAt(back, 'B1')]).toEqual([35, 'A1*2', 14])
  expect(copy(madeFile({ sheets: [sheet] }), 'full', 11)).not.toHaveProperty('notes')
})
