import { gzipSync } from 'node:zlib'
import * as core from '@office/core'
import * as draw from '@office/draw'
import * as editor from '@office/draw/editor'
import { publicationData, type Selection } from '@office/office-addins'
import * as ooxml from '@office/ooxml'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'

const xml = ooxml.readXml,
  accepts = (schema: Schema.Codec<unknown, unknown>, ...values: readonly unknown[]): readonly boolean[] =>
    values.map((value) => Result.isSuccess(readAs(schema, value)))

it('C09 takes the IDs, numbers and lists that a recorded step may hold, and refuses the others', () => {
  expect(accepts(core.givenId('PersonId'), 'ana.b@c|1', 'ana b', '')).toEqual([true, false, false])
  expect(accepts(core.counting('Pages'), 0, 3, -1, 1.5)).toEqual([true, true, false, false])
  expect(accepts(core.lastingNumber('Width'), 1.5, '1.5')).toEqual([true, false])
  expect(accepts(core.nonEmpty(Schema.String), ['a', 'a'], [])).toEqual([true, false])
  expect(accepts(core.someOf(Schema.String), ['a', 'b'], ['a', 'a'], [])).toEqual([true, false, false])
})
it('A02 stops with the name of a case that nobody handles', () => {
  expect(() => {
    Reflect.apply(core.neverHappens, undefined, [{ kind: 'sideways' }])
  }).toThrow(Error)
  expect(core.neverOver()).toBe(false)
})
it('T20 says which kinds of files are a preview', () => {
  expect([core.isPreview('pdf'), core.isPreview('spreadsheet')]).toEqual([true, false])
  expect(core.previewOf('pdf')).toMatchObject({ kind: 'pdf' })
  expect(core.previewOf('spreadsheet')).toBeUndefined()
})
it('N05 compares numbers and takes logarithms with the 15 digits of Excel', () => {
  expect([core.same(0.1 + 0.2, 0.3), core.same(1, 1.000_001)]).toEqual([true, false])
  expect([1000, 1, 0, -1].map(core.logarithm10)).toEqual([3, 0, Number.NEGATIVE_INFINITY, Number.NaN])
  expect(core.logarithm10(5e-324)).toBeCloseTo(-323.306, 3)
})
it('F01 reads names, shares and the ends of tags in the XML of a file', () => {
  const root = xml('<a:lin a:x="1" pos="25000" half="50%" wrong="wide"/>')
  expect(ooxml.localName(root.name)).toBe('lin')
  expect(['pos', 'half', 'wrong', 'none'].map((name) => ooxml.shareAt(root, name))).toEqual([
    0.25,
    0.5,
    undefined,
    undefined,
  ])
  expect(ooxml.shareIn(' 12.5% ')).toBe(0.125)
  expect(ooxml.tagEnd('<a b=">"><c/>', 0)).toBe(9)
  expect(ooxml.tagEnd('<!-- > --><c/>', 0)).toBe(10)
  expect(ooxml.cutOff).toThrow(ooxml.BrokenXml)
  expect(ooxml.sizeWhenInflated(gzipSync('a'.repeat(1234)))).toBe(1234)
})
it('F01 counts equal faults of a file, and says how many more kinds there are', () => {
  const fault = (kind: ooxml.FaultKind) => ({ kind, part: 'word/document.xml', place: '', message: '' })
  expect(ooxml.faultsInWords([fault('wrong order'), fault('wrong order'), fault('bad name')], 1)).toBe(
    '2 x "wrong order" in word/document.xml, and 1 more kinds',
  )
})
it('D05 measures turned shapes, gradients and lines', () => {
  expect([draw.degreesTo(0, 0), draw.degreesTo(1, 0), draw.degreesTo(0, 1)]).toEqual([0, 0, 90])
  expect([draw.sine(30), draw.cosine(60)].map((n) => Math.round(n * 1e9) / 1e9)).toEqual([0.5, 0.5])
  expect(draw.tangent(45)).toBeCloseTo(1, 12)
  expect([0, 90, 200].map(draw.lying)).toEqual([false, true, false])
  expect(
    draw.radialPaint({ x: 10, y: 0, width: 60, height: 80 }, { x: 0.5, y: 0.5 }, [
      { at: 1, colour: '#000000', opacity: 1 },
      { at: 0, colour: '#ffffff', opacity: 1 },
    ]),
  ).toMatchObject({ kind: 'radial', centre: [40, 40], radius: 50, stops: [{ at: 0 }, { at: 1 }] })
  expect(draw.presetShape('rect')).toBeDefined()
  expect(draw.presetShape('nothing')).toBeUndefined()
})
it('D10 knows the size of an old picture, how it is cut and coloured, and what is a picture at all', () => {
  const wmf = new Uint8Array(22),
    view = new DataView(wmf.buffer)
  view.setUint32(0, 0x9ac6cdd7, true)
  for (const [at, value] of [
    [10, 1440],
    [12, 720],
    [14, 1440],
  ] as const)
    view.setInt16(at, value, true)
  expect(draw.naturalSize(wmf)).toMatchObject({ width: 72, height: 36 })
  expect(draw.naturalSize(new Uint8Array(22))).toBeUndefined()
  expect(draw.oldPictureLook(xml('<v:imagedata cropleft="32768f" grayscale="t"/>'))).toMatchObject({
    crop: { left: 0.5, top: 0 },
    recolour: [{ kind: 'grey' }],
  })
  expect(['<a:blip/>', '<v:imagedata/>', '<a:t/>'].map((text) => draw.showsPictureOrHides(xml(text)))).toEqual([
    true,
    true,
    false,
  ])
})
it('H02 finds the cells that a chart names, and leaves out what is no range', () => {
  expect(draw.cellsIn("'My sheet'!$B$2:$C$4")).toBeDefined()
  expect(draw.cellsIn('SUM(A1)')).toBeUndefined()
})
it('F05 writes a file that was opened with protection only with its protection', () => {
  expect(draw.staysProtected()).toMatchObject({ refused: 'not_allowed' })
  expect(['a.xlsx', 'a.docx', 'a.pdf'].map(draw.takesPassword)).toEqual([true, true, false])
})
it('W08 compares places in a text, and knows a draft that is not saved', () => {
  const at = (block: string, place: number) => ({ block, at: place }),
    order = (a: string, b: string): number => a.localeCompare(b)
  expect(editor.inOrder({ order }, at('a', 3), at('a', 1))).toBe(2)
  expect(editor.inOrder({ order }, at('a', 3), at('b', 1))).toBeLessThan(0)
  expect([editor.samePlace(at('a', 1), at('a', 1)), editor.sameSpot(at('a', 1), at('a', 2))]).toEqual([true, false])
  expect(editor.nothingChosen({ anchor: at('a', 1), head: at('a', 1) })).toBe(true)
  const typing = { doing: 'typing', was: 'one', text: 'two' } as const
  expect([editor.holdsPlace(typing), editor.isUnfinished(typing)]).toEqual([true, true])
  expect(editor.isUnfinished({ ...typing, text: 'one' })).toBe(false)
  expect([editor.isOffline({ line: 'offline' }), editor.isOffline({ line: 'connected' })]).toEqual([true, false])
})
it('L01 names the cells that somebody copied, and asks before a linked number is typed over', () => {
  expect(editor.spanOfCopied({ file: 'f_1', sheet: 'Costs', rows: [2, 3], columns: ['B', 'C'] })).toBe('Costs!B2:C3')
  expect(editor.overLinkSays({ address: 'Costs!B2', file: 'Budget' })).toBe(
    'This number comes from Budget, Costs!B2. Type over it and it no longer updates.',
  )
})
it('H14 goes from mark to mark of a chart with the arrow keys', () => {
  const mark = (series: number, point: number) => ({
    series,
    seriesId: series,
    point,
    key: point,
    value: 1,
    axis: 'first' as const,
    frame: { x: 0, y: 0, width: 1, height: 1 },
  })
  const marks = [mark(0, 0), mark(0, 1), mark(1, 0), mark(1, 1)]
  expect(editor.nextMark(marks, marks[0], 'ArrowRight')).toBe(marks[1])
  expect(editor.nextMark(marks, marks[1], 'ArrowRight')).toBe(marks[0])
  expect(editor.nextMark(marks, marks[1], 'ArrowDown')).toBe(marks[3])
  expect(editor.nextMark(marks, marks[1], 'a')).toBeUndefined()
})

it('F01 writes the bytes of a picture as text and reads them again', () => {
  const bytes = Uint8Array.from([0, 255, 137, 80])
  expect(draw.base64(bytes)).toBe('AP+JUA==')
  expect(draw.fromBase64('AP+JUA==')).toEqual(bytes)
})
it('T20 publishes the chosen fields of the visible rows from Excel, and no hidden field [cap:WORK-K2]', () => {
  const text = (value: string) =>
      ({ kind: 'text', value, text: value, formula: undefined, format: undefined }) as const,
    selection: Selection = {
      table: { id: '1', name: 'Costs' },
      fields: [],
      sheetId: 's',
      sheetName: 'Costs',
      address: 'A1:B3',
      row: 0,
      column: 0,
      dateSystem: 'unknown',
      rows: [
        [text('Item'), text('Margin')],
        [text('Rent'), text('a')],
        [text('Food'), text('b')],
      ],
      shown: [],
      hiddenRows: [false, true, false],
      hiddenColumns: [false, true],
    }
  expect(publicationData(selection, [0])).toMatchObject({ headers: ['Item'], rows: [[{ value: 'Food' }]] })
  expect(publicationData(selection, [1])).toMatchObject({ refused: 'not_allowed' })
})
it('H04 puts a chart back into the frame that it came in, with the parts around it', () => {
  const chart = '<cx:chart xmlns:cx="x" r:id="old"/>',
    around = {
      relation: 'x',
      content: 'x',
      graphic: xml(`<a:graphicData uri="x">${chart}</a:graphicData>`),
      shell: xml('<mc:AlternateContent><mc:Choice Requires="cx1"/><mc:Fallback/></mc:AlternateContent>'),
    }
  expect(
    ooxml.writeXml(draw.chartAround(xml('<p:frame><a:graphicData uri="new"/></p:frame>'), around, 'rId7'), false),
  ).toBe(
    `<mc:AlternateContent><mc:Choice Requires="cx1"><p:frame><a:graphicData uri="x">${chart.replace('old', 'rId7')}</a:graphicData></p:frame></mc:Choice><mc:Fallback/></mc:AlternateContent>`,
  )
})
it('F11 lets only the author or an owner change the words of a comment in a file that came back', () => {
  const [ana, ben, owner] = [
    { person: 'ana', isOwner: false },
    { person: 'ben', isOwner: false },
    { person: 'eva', isOwner: true },
  ]
  expect([ana, ben, owner, undefined].map((who) => core.mayChangeWordsOf(who, 'ana'))).toEqual([
    true,
    false,
    true,
    true,
  ])
})
