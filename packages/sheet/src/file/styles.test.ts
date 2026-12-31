import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { Amount, UserText } from '@office/core'
import { FixedColour } from '../model/style.ts'
import { cellAt, faultsIn, madeFile, opened, partIn, plainStyles, put, written } from './made-file.ts'

describe('the styles of a file', () => {
  it('S07 reads theme colours, tints, the old palette, and number formats', () => {
    const styles = plainStyles
      .replace(
        '<fonts count="1">',
        '<numFmts count="1"><numFmt numFmtId="170" formatCode="0.0&quot;x&quot;"/></numFmts><fonts count="2"><font><b/><i/><strike/><u val="double"/><vertAlign val="superscript"/><sz val="9.5"/><color theme="4" tint="-0.249977111117893"/><name val="Arial"/><scheme val="minor"/></font>',
      )
      .replace('<fills count="2">', '<fills count="3">')
      .replace(
        '</fills>',
        '<fill><patternFill patternType="solid"><fgColor indexed="10"/><bgColor indexed="64"/></patternFill></fill></fills>',
      )
      .replace(
        '<cellXfs count="1">',
        '<cellXfs count="2"><xf numFmtId="170" fontId="0" fillId="2" borderId="0" xfId="0" quotePrefix="1"><alignment horizontal="centerContinuous" vertical="top" wrapText="1" indent="2" textRotation="255"/><protection locked="0" hidden="1"/></xf>',
      )
    const style = opened(madeFile({ sheets: [{}], styles })).style(0)
    expect(style).toMatchObject({
      numberFormat: '0.0"x"',
      locked: false,
      hidden: true,
      quoted: true,
      font: {
        name: 'Arial',
        size: 9.5,
        bold: true,
        italic: true,
        strike: true,
        underline: 'double',
        raised: 'superscript',
        colour: { theme: 4 },
        scheme: 'minor',
      },
      alignment: { across: 'centerContinuous', down: 'top', wrap: true, indent: 2, turn: 255 },
    })
    expect(style.fill.pattern).toBe('solid')
  })
  it('F12 adds a style without giving old ones another number', () => {
    const file = madeFile({
        sheets: [{ rows: '<row r="1"><c r="A1" s="0"><v>2</v></c><c r="B1"><v>3</v></c></row>' }],
      }),
      book = opened(file),
      [first] = book.styles
    if (first === undefined) throw new Error('There is always one style')
    const style = {
      ...first,
      font: { ...first.font, bold: true },
      fill: {
        pattern: 'solid',
        colour: { theme: Schema.decodeUnknownSync(Amount)(5), tint: Schema.decodeUnknownSync(Amount)(0.4) },
      },
      borders: { left: { kind: 'thin', colour: { rgb: Schema.decodeUnknownSync(FixedColour)('#123456') } } },
      numberFormat: Schema.decodeUnknownSync(UserText)('#,##0.00;[Red](#,##0.00)'),
    } as const
    put(book, 'B1', { style: book.numberOfStyle(style) })
    const saved = written(book).bytes,
      again = opened(saved)
    expect(partIn(saved, 'xl/worksheets/sheet1.xml')).toContain(
      '<c r="A1" s="0"><v>2</v></c><c r="B1" s="1"><v>3</v></c>',
    )
    expect({ ...again.style(cellAt(again, 'B1')?.style ?? 0), fromFile: 0 }).toEqual({ ...style, fromFile: 0 })
    expect(faultsIn(saved, file)).toEqual([])
  })
  it('F07 reads styles of programs that keep two versions of a font', () => {
    const styles = plainStyles.replace(
      '<fonts count="1">',
      '<fonts count="2"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="hs"><font><sz val="1"/></font></mc:Choice><mc:Fallback><font><sz val="20"/><name val="Arial"/></font></mc:Fallback></mc:AlternateContent>',
    )
    expect(opened(madeFile({ sheets: [{}], styles })).style(0).font.size).toBe(20)
  })
  it('F12 gives a new number format an ID that no format of the file has, also where LibreOffice wrote General as format 164', () => {
    const styles = plainStyles.replace(
        '<fonts count="1">',
        '<numFmts count="2"><numFmt numFmtId="164" formatCode="General"/><numFmt numFmtId="165" formatCode="0.00"/></numFmts><fonts count="1">',
      ),
      file = madeFile({ sheets: [{ rows: '<row r="1"><c r="A1" s="0"><v>2</v></c></row>' }], styles }),
      book = opened(file),
      [first] = book.styles
    if (first === undefined) throw new Error('There is always one style')
    put(book, 'A1', {
      style: book.numberOfStyle({ ...first, numberFormat: Schema.decodeUnknownSync(UserText)('0.000') }),
    })
    const saved = written(book).bytes
    expect(faultsIn(saved, file)).toEqual([])
    expect(opened(saved).style(cellAt(opened(saved), 'A1')?.style ?? 0).numberFormat).toBe('0.000')
  })
  it('F07 reads an empty number format as General', () => {
    const styles = plainStyles
      .replace(
        '<fonts count="1">',
        '<numFmts count="1"><numFmt numFmtId="170" formatCode=""/></numFmts><fonts count="1">',
      )
      .replace(/<cellXfs count="1"><xf numFmtId="0"/, '<cellXfs count="1"><xf numFmtId="170"')
    expect(styles).toContain('<xf numFmtId="170"')
    expect(opened(madeFile({ sheets: [{}], styles })).style(0).numberFormat).toBe('General')
  })
  it.each(['a typed cell', 'a bold cell'])(
    'F12 saves a file whose list of styles is empty with the styles that its cells then need, after %s',
    (what) => {
      const file = madeFile({
          sheets: [{ rows: '<row r="1"><c r="A1"><v>2</v></c><c r="B1"><v>3</v></c></row>' }],
          styles: '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>',
        }),
        book = opened(file),
        [first] = book.styles
      if (first === undefined) throw new Error('There is always one style')
      put(
        book,
        'A1',
        what === 'a typed cell'
          ? { typed: Schema.decodeUnknownSync(Amount)(5) }
          : { style: book.numberOfStyle({ ...first, font: { ...first.font, bold: true } }) },
      )
      const saved = written(book).bytes
      expect(faultsIn(saved, file)).toEqual([])
      expect(opened(saved).style(cellAt(opened(saved), 'A1')?.style ?? 0).font.bold).toBe(what === 'a bold cell')
    },
  )
})
