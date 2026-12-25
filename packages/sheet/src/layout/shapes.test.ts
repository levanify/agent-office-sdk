import { readFile } from 'node:fs/promises'
import { loadFonts, type FontBook, type Instruction, type Matrix } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { madeFile, opened, put, related, typed, written, type FileText } from '../file/made-file.ts'
import { openSnapshot } from '../file/snapshot.ts'
import { snapshotFor } from '../read/for-role.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { sheetPages } from './print.ts'
import { SheetMetrics } from './sheet-metrics.ts'
import { drawDrawings } from './drawings.ts'

const corner = (name: string, column: number, row: number): string =>
  `<xdr:${name}><xdr:col>${column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${name}>`
const anchored = (inside: string, to: readonly [number, number] = [4, 5]): string =>
  `<xdr:twoCellAnchor>${corner('from', 1, 1)}${corner('to', ...to)}${inside}<xdr:clientData/></xdr:twoCellAnchor>`
const drawing = (...anchors: readonly string[]): FileText => ({
  sheets: [
    {
      rows: '<row r="1"><c r="A1"><v>1250</v></c></row><row r="20"><c r="K20"><v>2</v></c></row>',
      after: '<drawing r:id="d"/>',
      relations: related('d', 'drawing', '../drawings/drawing1.xml'),
    },
  ],
  types: typed('xl/drawings/drawing1.xml', 'drawing'),
  parts: {
    'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchors.join('')}</xdr:wsDr>`,
  },
})
interface Form {
  readonly name?: string
  readonly place?: string
  readonly kind?: string
  readonly look?: string
  readonly text?: string
  readonly body?: string
  readonly link?: string
  readonly more?: string
  readonly style?: string
}
const solid = (colour: string): string => `<a:solidFill><a:srgbClr val="${colour}"/></a:solidFill>`
const shape = ({
  name = 'Box',
  place = '<a:xfrm/>',
  kind = 'rect',
  look = solid('FFF2CC'),
  text,
  body = '',
  link = '',
  more = '',
  style = '',
}: Form): string =>
  `<xdr:sp macro="" textlink="${link}"><xdr:nvSpPr><xdr:cNvPr id="2" name="${name}" ${more}/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>${place}<a:prstGeom prst="${kind}"><a:avLst/></a:prstGeom>${look}</xdr:spPr>${style}${text === undefined ? '' : `<xdr:txBody><a:bodyPr ${body}/><a:p><a:r><a:rPr sz="1100"/><a:t>${text}</a:t></a:r></a:p></xdr:txBody>`}</xdr:sp>`
const arrow = `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="Arrow"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm/><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="25400">${solid('C00000')}<a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:cxnSp>`
const pair = (place: string, ...inside: readonly string[]): string =>
  `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="Pair"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>${place}</xdr:grpSpPr>${inside.join('')}</xdr:grpSp>`

interface Seen {
  readonly path?: string
  readonly fill?: string
  readonly stroke?: string
  readonly text?: string
  readonly matrix: Matrix
}
const times = ([a, b, c, d, e, f]: Matrix, [g, h, i, j, k, l]: Matrix): Matrix => [
  a * g + c * h,
  b * g + d * h,
  a * i + c * j,
  b * i + d * j,
  a * k + c * l + e,
  b * k + d * l + f,
]
const flat = (all: readonly Instruction[], matrix: Matrix = [1, 0, 0, 1, 0, 0]): readonly Seen[] =>
  all.flatMap((i): readonly Seen[] => {
    if (i.kind === 'group') return flat(i.inside, times(matrix, i.matrix))
    if (i.kind === 'clip') return flat(i.inside, matrix)
    if (i.kind === 'glyphs') return [{ text: i.text, matrix }]
    return i.kind === 'path'
      ? [
          {
            path: i.path,
            matrix,
            ...(i.fill?.kind === 'solid' ? { fill: i.fill.colour } : {}),
            ...(i.stroke === undefined ? {} : { stroke: i.stroke.colour }),
          },
        ]
      : []
  })
const wordsOf = (all: readonly Seen[]): string => all.map((s) => s.text ?? '').join('')
const rounded = ({ matrix }: Seen): readonly number[] => matrix.map((n) => Math.round(n * 100) / 100 + 0)

describe('shapes and text boxes on a sheet', () => {
  let fonts: FontBook
  beforeAll(async () => {
    fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
  })
  const read = (...anchors: readonly string[]): ReturnType<typeof opened> => opened(madeFile(drawing(...anchors)))
  const shown = (
    book: WorkbookReader,
  ): { readonly seen: readonly Seen[]; readonly notes: readonly string[]; readonly words: string } => {
    const [sheet] = book.sheets
    if (sheet === undefined) throw new Error('There is no sheet')
    const metrics = new SheetMetrics(book, sheet, fonts),
      { instructions, notExact } = drawDrawings(metrics, { x: 0, y: 0, width: 2_000, height: 2_000 }),
      seen = flat(instructions)
    return { seen, notes: notExact, words: wordsOf(seen) }
  }

  it('D10 draws a text box, an arrow with its head and a rectangle, and has nothing to say about them', () => {
    const { seen, notes, words } = shown(
      read(
        anchored(shape({ text: 'Growth is lower' })),
        anchored(arrow, [4, 1]),
        anchored(shape({ look: `${solid('4472C4')}<a:ln w="12700">${solid('203864')}</a:ln>` })),
      ),
    )
    expect([words.replaceAll(' ', ''), notes]).toEqual(['Growthislower', []])
    expect(seen.filter((s) => s.path !== undefined).map(({ fill, stroke }) => [fill, stroke])).toEqual([
      ['#FFF2CC', undefined],
      [undefined, '#C00000'],
      ['#C00000', undefined],
      ['#4472C4', undefined],
      [undefined, '#203864'],
    ])
  })
  it('D10 takes the colours of the style of a shape when it has none of its own', () => {
    const ref = (name: string, idx: string, colour: string): string =>
        `<a:${name} idx="${idx}"><a:schemeClr val="${colour}"/></a:${name}>`,
      style = `<xdr:style>${ref('lnRef', '2', 'accent2')}${ref('fillRef', '1', 'accent1')}${ref('effectRef', '0', 'accent1')}${ref('fontRef', 'minor', 'lt1')}</xdr:style>`
    const { seen } = shown(read(anchored(shape({ look: '', style, text: 'Step' }))))
    expect(seen.flatMap((s) => [s.fill, s.stroke].filter((c) => c !== undefined))).toEqual(['#4472C4', '#ED7D31'])
  })
  it('D10 R01 shows the text of the cell that a shape points at, as the cell shows it, and follows the cell', () => {
    const book = read(anchored(shape({ text: 'Saved', link: 'Sheet1!$A$1' })))
    expect(shown(book).words).toBe('1250')
    put(book, 'A1', { typed: 'Plan' })
    expect(shown(book)).toMatchObject({ words: 'Plan', notes: [] })
    expect(shown(opened(written(book).bytes)).words).toBe('Plan')
  })
  it('D10 shows the saved text with a note when the cell of a shape is in another file', () => {
    const { words, notes } = shown(read(anchored(shape({ name: 'Total', text: 'Saved', link: '[1]Sheet9!$A$1' }))))
    expect([words, notes]).toEqual([
      'Saved',
      ['Total: It shows the text that was saved with it, because the cell that gives its text cannot be read'],
    ])
  })
  it('D10 leaves out hidden shapes, also inside a group', () => {
    const { seen } = shown(
      read(
        anchored(shape({ text: 'Secret', more: 'hidden="1"' })),
        anchored(pair('<a:xfrm/>', shape({ text: 'Secret', more: 'hidden="1"' }), shape({ text: 'Open' }))),
      ),
    )
    expect(wordsOf(seen)).toBe('Open')
  })
  it('D10 puts the shapes of a group in their places, and keeps the words of a mirrored one readable', () => {
    const place = (x: number, flip = ''): string =>
      `<a:xfrm ${flip}><a:off x="${x}" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm>`
    const { seen } = shown(
      read(
        anchored(
          pair(
            '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/><a:chOff x="0" y="0"/><a:chExt cx="2000000" cy="1000000"/></a:xfrm>',
            shape({ place: place(0), text: 'One' }),
            shape({ place: place(1_000_000, 'flipH="1"'), text: 'Two' }),
          ),
        ),
      ),
    )
    const [one, , two] = seen,
      words = seen.filter((s) => s.text !== undefined)
    expect([one, two].map((s) => (s === undefined ? [] : rounded(s)))).toEqual([
      [1, 0, 0, 1, 48, 15],
      [-1, 0, 0, 1, 192, 15],
    ])
    expect(words.map((s) => rounded(s).slice(0, 4))).toEqual([
      [1, 0, 0, 1],
      [1, 0, 0, 1],
    ])
  })
  it('D10 turns a shape and its words about its middle', () => {
    const { seen } = shown(read(anchored(shape({ place: '<a:xfrm rot="5400000"/>', text: 'Up' }))))
    expect(seen.map((s) => rounded(s).slice(0, 4))).toEqual([
      [0, 1, -1, 0],
      [0, 1, -1, 0],
    ])
  })
  it('D10 P01 draws a shape that fades from one colour to another', () => {
    const faded =
        '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>',
      page = sheetPages(read(anchored(shape({ name: 'Banner', look: faded }))), { fonts }).page(0)
    expect(JSON.stringify(page)).toContain(
      '"stops":[{"at":0,"colour":"#FF0000","opacity":1},{"at":1,"colour":"#0000FF","opacity":1}]',
    )
    expect(page?.notExact).toEqual([])
  })
  it('D10 P01 says by name what it cannot draw, on every page that shows it', () => {
    const hatched =
        '<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:srgbClr val="0000FF"/></a:bgClr></a:pattFill><a:effectLst><a:outerShdw/></a:effectLst>',
      slicer =
        '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="Region"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr></xdr:graphicFrame>'
    const notes =
      sheetPages(read(anchored(shape({ name: 'Banner', look: hatched })), anchored(slicer)), { fonts })
        .page(0)
        ?.notExact.join('\n') ?? ''
    expect(notes).toContain('Banner: A shape with a pattern is drawn in one colour')
    expect(notes).toMatch(/Banner: .*shadow/i)
    expect(notes).toContain('Region is a drawing that is shown as an empty frame')
  })
  it('D10 V11 shows a viewer the text boxes that stand on the sheet, and no shape that reads a cell', () => {
    const viewer = openSnapshot(
      snapshotFor(
        read(anchored(shape({ text: 'For all' })), anchored(shape({ text: 'Saved', link: 'Sheet1!$A$1' }))),
        'viewer',
      ),
    )
    expect(shown(viewer).words.replaceAll(' ', '')).toBe('Forall')
  })
})
