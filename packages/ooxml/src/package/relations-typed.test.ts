import { describe, expect, it } from 'vitest'
import { checkPackage } from '../check/check-package.ts'
import { bytesOfText } from '../xml/encoding.ts'
import { OfficePackage } from './office-package.ts'

const types = 'http://schemas.openxmlformats.org/package/2006/content-types', relations = 'http://schemas.openxmlformats.org/package/2006/relationships', linked = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const override = (path: string, type: string): string => `<Override PartName="/${path}" ContentType="${type}"/>`, relationsType = 'application/vnd.openxmlformats-package.relationships+xml'
const own = 'application/vnd.openxmlformats-officedocument.spreadsheetml', sheet = 'xl/worksheets/sheet1.xml'
const oneByOne = (): OfficePackage => new OfficePackage(new Map(Object.entries({
  '[Content_Types].xml': `<Types xmlns="${types}">${override('_rels/.rels', relationsType)}${override('xl/_rels/workbook.xml.rels', relationsType)}${override('xl/workbook.xml', `${own}.sheet.main+xml`)}${override(sheet, `${own}.worksheet+xml`)}</Types>`,
  '_rels/.rels': `<Relationships xmlns="${relations}"><Relationship Id="rId1" Type="${linked}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  'xl/workbook.xml': `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${linked}"><sheets><sheet name="One" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${relations}"><Relationship Id="rId1" Type="${linked}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  [sheet]: '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>',
}).map(([path, text]) => [path, bytesOfText(text)])))
const typed = (pack: OfficePackage): readonly string[] => checkPackage(pack).filter(({ kind }) => /content type/.test(kind)).map(({ kind, part }) => `${kind} ${part}`)
describe('a file that says the type of each part one by one', () => {
  it('F09 says the type of new relations too', () => {
    const pack = oneByOne(), path = 'xl/worksheets/_rels/sheet1.xml.rels'
    pack.relate(sheet, `${linked}/hyperlink`, 'https://example.com/', true)
    expect([pack.contentType(path), typed(pack)]).toEqual([relationsType, []])
  })
  it('F09 says nothing more about relations that went, alone or with their part', () => {
    const alone = oneByOne(), whole = oneByOne()
    for (const pack of [alone, whole]) pack.relate(sheet, `${linked}/hyperlink`, 'https://example.com/', true)
    alone.setRelations(sheet, [])
    whole.remove(sheet)
    expect([alone, whole].map((pack) => typed(pack))).toEqual([[], []])
  })
})
