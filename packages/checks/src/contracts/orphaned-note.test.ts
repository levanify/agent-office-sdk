import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { accepted, noteHost } from './plain-note.ts'

const comments =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:v2="http://schemas.openxmlformats.org/spreadsheetml/2006/main/v2" mc:Ignorable="v2"><authors><author>Analyst</author><author>tc={0FA5A3F2-5C55-AAE9-D4D5-D24338A93D4E}</author></authors><commentList><comment ref="B8" authorId="0"><text><r><rPr><sz val="10"/><rFont val="Arial"/><family val="2"/></rPr><t xml:space="preserve">Awaiting filing</t></r></text><mc:AlternateContent><mc:Choice Requires="v2"><commentPr autoFill="true" autoScale="false" colHidden="false" locked="false" rowHidden="false" textHAlign="justify" textVAlign="top"><anchor moveWithCells="false" sizeWithCells="false"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>15</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>10</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>31</xdr:colOff><xdr:row>11</xdr:row><xdr:rowOff>9</xdr:rowOff></xdr:to></anchor></commentPr></mc:Choice><mc:Fallback></mc:Fallback></mc:AlternateContent></comment><comment ref="C8" authorId="0"><text><r><rPr><sz val="10"/><rFont val="Arial"/><family val="2"/></rPr><t xml:space="preserve">Tax included</t></r></text><mc:AlternateContent><mc:Choice Requires="v2"><commentPr autoFill="true" autoScale="false" colHidden="false" locked="false" rowHidden="false" textHAlign="justify" textVAlign="top"><anchor moveWithCells="false" sizeWithCells="false"><xdr:from><xdr:col>3</xdr:col><xdr:colOff>15</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>10</xdr:rowOff></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:colOff>31</xdr:colOff><xdr:row>11</xdr:row><xdr:rowOff>9</xdr:rowOff></xdr:to></anchor></commentPr></mc:Choice><mc:Fallback></mc:Fallback></mc:AlternateContent></comment><comment ref="D8" authorId="1"><text><r><rPr><sz val="10"/><rFont val="Arial"/><family val="2"/></rPr><t xml:space="preserve">[Threaded comment]&#10;&#10;Your version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924&#10;&#10;Comment:&#10;    Please confirm</t></r></text><mc:AlternateContent><mc:Choice Requires="v2"><commentPr autoFill="true" autoScale="false" colHidden="false" locked="false" rowHidden="false" textHAlign="justify" textVAlign="top"><anchor moveWithCells="false" sizeWithCells="false"><xdr:from><xdr:col>4</xdr:col><xdr:colOff>15</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>10</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:colOff>31</xdr:colOff><xdr:row>11</xdr:row><xdr:rowOff>9</xdr:rowOff></xdr:to></anchor></commentPr></mc:Choice><mc:Fallback></mc:Fallback></mc:AlternateContent></comment></commentList></comments>'
const marker = 'tc={0FA5A3F2-5C55-AAE9-D4D5-D24338A93D4E}'

function read(part: string) {
  const source = workbooks.create('Returns', noteHost())
  try {
    accepted(
      source.edit([
        { edit: 'setCells', at: 'Sheet1!C8', values: [[42, 8, 5]] },
        { edit: 'setNote', cell: 'Sheet1!B8', text: 'Awaiting filing' },
        { edit: 'setNote', cell: 'Sheet1!C8', text: 'Tax included' },
        { edit: 'setNote', cell: 'Sheet1!D8', text: 'Legacy' },
      ]),
    )
    const file = OfficePackage.open(accepted(source.exportOffice('full')).bytes)
    file.setBytes('xl/comments1.xml', new TextEncoder().encode(part))
    const imported = accepted(workbooks.importOffice(file.save(), 'Calc.xlsx', noteHost()))
    try {
      const cells = accepted(imported.objects('Sheet1!B8:E8')).objects.map(({ cell }) => cell?.note ?? null)
      const count = accepted(imported.objects('Sheet1!D8')).objects[0]?.cell?.value
      return { cells, count }
    } finally {
      imported.dispose()
    }
  } finally {
    source.dispose()
  }
}

it('S26 keeps Calc’s orphaned Excel compatibility message separate from the two moved plain notes [cap:SH-65] [cap:CMD-SPREADSHEET-SET-NOTE]', () => {
  expect(read(comments)).toEqual({ cells: ['Awaiting filing', 'Tax included', null, null], count: 8 })
})

it('S26 retains genuine notes when only one fallback marker matches [cap:SH-65] [cap:CMD-SPREADSHEET-SET-NOTE]', () => {
  for (const author of ['Analyst', 'tc=West', 'tc={incorrect}', marker + 'x']) {
    expect(read(comments.replace(marker, author)).cells[2]).toContain('Please confirm')
  }
  for (const part of [
    comments.replace('Your version', 'My version'),
    comments.replace('Comment:', 'Question:'),
    comments.replace('870924', '870925'),
    comments.replace('[Threaded comment]', '[Plain note]'),
  ])
    expect(read(part).cells[2]).toContain('Please confirm')
})
