import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { madeFile, opened, partIn, related, typed, written } from '../file/made-file.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { atNine, contextOf, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'

const office = 'http://schemas.microsoft.com/office/2006/relationships/',
  drawingName = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  relation = (id: string, type: string, target: string): string =>
    `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`,
  corner = (name: string, column: number, row: number): string =>
    `<${name}><xdr:col>${column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></${name}>`
const button = (link: string, follows = 'moveWithCells="1" sizeWithCells="1"'): string =>
  `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><controls><mc:AlternateContent><mc:Choice Requires="x14"><control shapeId="1025" r:id="p" name="Button 1"><controlPr defaultSize="0" macro="[0]!Refresh"><anchor ${follows}>${corner('from', 4, 1)}${corner('to', 6, 2)}</anchor></controlPr></control></mc:Choice></mc:AlternateContent></controls></mc:Choice></mc:AlternateContent>${link}`
const vml = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s1025" type="#_x0000_t201"><x:ClientData ObjectType="Checkbox"><x:Anchor>4, 0, 1, 0, 6, 0, 2, 0</x:Anchor><x:FmlaMacro>[0]!Refresh</x:FmlaMacro><x:FmlaLink>$B$3</x:FmlaLink></x:ClientData></v:shape></xml>`
const shape = `<xdr:wsDr xmlns:xdr="${drawingName}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor>${corner('xdr:from', 1, 5)}${corner('xdr:to', 3, 7)}<xdr:sp macro="[0]!Print" textlink="Inputs!$B$3"><xdr:nvSpPr><xdr:cNvPr id="2" name="Title"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`
function model(link = 'Inputs!$B$3:$B$4', follows?: string): OpenSheet {
  const bytes = madeFile({
    sheets: [
      {
        name: 'Inputs',
        open: `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:xdr="${drawingName}">`,
        rows: '<row r="3"><c r="B3"><v>7</v></c></row><row r="4"><c r="B4"><v>8</v></c></row>',
        after: `<legacyDrawing r:id="v"/>${button('', follows)}`,
        relations:
          related('v', 'vmlDrawing', '../drawings/vmlDrawing1.vml') +
          relation(
            'p',
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp',
            '../ctrlProps/ctrlProp1.xml',
          ),
      },
      { name: 'Cover', after: '<drawing r:id="d"/>', relations: related('d', 'drawing', '../drawings/drawing1.xml') },
    ],
    workbook: {
      type: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
      relations: relation('m', `${office}vbaProject`, 'vbaProject.bin'),
    },
    types: `${typed('xl/drawings/drawing1.xml', 'drawing')}<Override PartName="/xl/ctrlProps/ctrlProp1.xml" ContentType="application/vnd.ms-excel.controlproperties+xml"/>`,
    parts: {
      'xl/drawings/vmlDrawing1.vml': vml,
      'xl/drawings/drawing1.xml': shape,
      'xl/ctrlProps/ctrlProp1.xml': `<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="Drop" fmlaLink="$B$3" fmlaRange="${link}"/>`,
      'xl/vbaProject.bin': Uint8Array.of(1, 2, 3),
      'xl/_rels/vbaProject.bin.rels': relation(
        's',
        'http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile',
        'vbaProjectSignatureAgile.bin',
      ),
      'xl/vbaProjectSignatureAgile.bin': Uint8Array.of(4, 5),
    },
  })
  return openSheet(saveSnapshot(opened(bytes)))
}
const ask = (file: OpenSheet, edit: Readonly<Record<string, unknown>> & { readonly edit: string }): string => {
  const tried = file.request([edit], contextOf(), atNine)
  return 'refusal' in tried ? tried.refusal.message : 'done'
}
const saved = (file: OpenSheet) => {
  const { bytes } = written(file.reader)
  return {
    bytes,
    control: partIn(bytes, 'xl/ctrlProps/ctrlProp1.xml'),
    vml: partIn(bytes, 'xl/drawings/vmlDrawing1.vml'),
    sheet: partIn(bytes, 'xl/worksheets/sheet1.xml'),
    cover: partIn(bytes, 'xl/drawings/drawing1.xml'),
  }
}
it('F05 moves buttons, the cells they are linked to and the text of shapes along with inserted rows and new names', () => {
  const file = model()
  expect(ask(file, { edit: 'insertRows', before: 'Inputs!1', count: 2 })).toBe('done')
  expect(ask(file, { edit: 'insertColumns', before: 'Inputs!A', count: 1 })).toBe('done')
  expect(ask(file, { edit: 'renameSheet', sheet: 'Inputs', name: 'My inputs' })).toBe('done')
  const { bytes, control, vml: shapes, sheet, cover } = saved(file)
  expect(control).toContain('fmlaLink="$C$5"')
  expect(control).toContain(`fmlaRange="'My inputs'!$C$5:$C$6"`)
  expect(shapes).toContain('<x:Anchor>5, 0, 3, 0, 7, 0, 4, 0</x:Anchor>')
  expect(shapes).toContain('<x:FmlaLink>$C$5</x:FmlaLink>')
  expect(shapes).toContain('<x:FmlaMacro>[0]!Refresh</x:FmlaMacro>')
  expect([...sheet.matchAll(/<xdr:(?:row|col)>(\d+)/g)].map((m) => m[1])).toEqual(['5', '3', '7', '4'])
  expect(sheet).toContain('macro="[0]!Refresh"')
  expect(cover).toContain(`textlink="'My inputs'!$C$5"`)
  expect(cover).toContain('macro="[0]!Print"')
  const parts = OfficePackage.open(bytes)
  expect(parts.bytes('xl/vbaProject.bin')).toEqual(Uint8Array.of(1, 2, 3))
  expect(parts.bytes('xl/vbaProjectSignatureAgile.bin')).toEqual(Uint8Array.of(4, 5))
})
it('F05 leaves every part with a button as it was when nothing moved', () => {
  const file = model(),
    before = saved(file)
  expect(ask(file, { edit: 'setCells', at: 'Inputs!B9', values: [[5]] })).toBe('done')
  const after = saved(file)
  expect([after.control, after.vml, after.cover]).toEqual([before.control, before.vml, before.cover])
})
it('F05 keeps a button where it is when it does not move with cells, and says when its linked cell is gone', () => {
  const file = model(undefined, '')
  expect(ask(file, { edit: 'deleteRows', rows: 'Inputs!1:3' })).toBe('done')
  const { control, sheet, cover } = saved(file)
  expect(control).toContain('fmlaLink="#REF!"')
  expect(control).toContain('fmlaRange="Inputs!$B$1"')
  expect([...sheet.matchAll(/<xdr:row>(\d+)/g)].map((m) => m[1])).toEqual(['1', '2'])
  expect(cover).toContain('#REF!')
})
it('F05 still refuses to move cells when a control is linked in a way that we cannot follow', () => {
  expect(ask(model('OFFSET(Inputs!$B$3,0,0,2)'), { edit: 'insertRows', before: 'Inputs!1', count: 1 })).toContain(
    'cannot move it along: xl/ctrlProps/ctrlProp1.xml',
  )
})
