import { describe, expect, it } from 'vitest'
import { atNine, calculated, contextOf, openSheet } from '../changing/on-the-rich-workbook.ts'
import { randomFrom } from '../changing/random-edits.ts'
import { columnLetters } from '../model/address.ts'
import { faultsIn, madeFile, opened, partIn, valueAt, written } from './made-file.ts'
import { openSnapshot } from './snapshot.ts'

const insides = ['', '<c r="Z9"><v>77</v></c>', '<row r="9"><c r="Z9"><v>77</v></c></row>', '<extLst><ext uri="deep"><r/></ext></extLst>', '<x:c xmlns:x="urn:x" a="1>2" b=\'"\'>7</x:c>', '<!-- </row> --><f>1</f>', '<![CDATA[</c></row></sheetData>]]>', '<v>5</v><is><t>a</t></is>', '<rowBreaks/><cols/>'] as const
const around = {
  before: ['<sheetPr><tabColor rgb="FF00FF00"/></sheetPr>', '<dimension ref="A1:D4"/>', '<sheetViews><sheetView workbookViewId="0"><selection activeCell="A1"/>EXT</sheetView>EXT</sheetViews>', '<sheetFormatPr defaultRowHeight="15"/>', '<cols><col min="2" max="2" width="20" customWidth="1"/></cols>'],
  after: ['<conditionalFormatting sqref="A1:A4"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>3</formula>EXT</cfRule>EXT</conditionalFormatting>', '<hyperlinks><hyperlink ref="A1" location="S!B2"/></hyperlinks>', '<pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/>', '<ignoredErrors><ignoredError sqref="A1" numberStoredAsText="1"/>EXT</ignoredErrors>', 'EXT'],
} as const

describe('what a sheet may hold beside its cells', () => {
  it('F05 stays readable and in its place, wherever a list of extensions stands', () => {
    for (let seed = 1; seed <= 25; seed++) {
      const random = randomFrom(seed * 911), maybe = (text: string, chance = 2): string => (random(chance) === 0 ? text : '')
      let n = 0
      const list = (): string => `<extLst><ext uri="u${++n}">${insides[random(insides.length)] ?? ''}</ext>${maybe(`<ext uri="u${++n}"/>`)}</extLst>`, filled = (parts: readonly string[]): string => parts.map((p) => maybe(p, 1 + random(2)).replaceAll('EXT', () => maybe(list()))).join('')
      const row = (r: number): string => `<row r="${r}">${[1, 2, 3].map((c) => (random(4) === 0 ? '' : `<c r="${columnLetters(c)}${r}">${c === 3 ? `<f>A${r}+1</f>` : ''}<v>${r * 10 + c}</v>${maybe(list(), 3)}</c>`)).join('')}${maybe(list())}</row>`
      const file = openSheet(calculated(opened(madeFile({ sheets: [{ name: 'S', before: filled(around.before), rows: [1, 2, 4].map(row).join(''), after: filled(around.after) }] }))))
      expect(faultsIn(written(file.reader).bytes), `${seed} as it came`).toEqual([])
      for (let step = 0; step < 4; step++) {
        const at = `S!${columnLetters(1 + random(4))}${1 + random(5)}`, edits = [{ edit: 'setCells', at, values: [[random(90)]] }, { edit: 'insertRows', before: `S!${1 + random(5)}`, count: 1 }, { edit: 'deleteRows', rows: `S!${1 + random(5)}:${1 + random(5)}` }, { edit: 'insertColumns', before: 'S!B', count: 1 }, { edit: 'clearCells', range: at, what: 'everything' }, { edit: 'setSize', rows: `S!${1 + random(5)}:${1 + random(5)}`, size: 30 }], edit = edits[random(edits.length)]
        if (edit === undefined) continue
        file.request([edit], contextOf('u_1', `s${step}`), atNine)
        const { bytes } = written(file.reader), said = `${seed}/${step} ${JSON.stringify(edit)}`, again = opened(bytes), model = openSnapshot(file.save())
        expect(faultsIn(bytes), said).toEqual([])
        for (let r = 1; r <= 8; r++) for (let c = 1; c <= 5; c++) { const cell = `S!${columnLetters(c)}${r}`; expect(valueAt(again, cell), `${said} ${cell}`).toEqual(valueAt(model, cell)) }
      }
    }
  })
  it('F05 a row keeps what stands behind its cells when a cell in it or another row changes', () => {
    const file = openSheet(calculated(opened(madeFile({ sheets: [{ name: 'S', rows: '<row r="1"><c r="B1"><v>42</v></c><extLst><ext uri="x"/></extLst></row><row r="2"><extLst><ext uri="y"/></extLst></row>' }] })))), xml = (): string => partIn(written(file.reader).bytes, 'xl/worksheets/sheet1.xml')
    for (const at of ['S!A4', 'S!C1', 'S!A2']) { file.request([{ edit: 'setCells', at, values: [[3]] }], contextOf(), atNine); expect(xml()).toMatch(/<extLst><ext uri="x"\/><\/extLst><\/row><row r="2">.*<extLst><ext uri="y"\/><\/extLst><\/row>/); expect(faultsIn(written(file.reader).bytes)).toEqual([]) }
  })
})
