import { OfficePackage, writeXml } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { chartIn, inWorkbook, inXml, type Alter, type ChartAtWork } from './uploaded-chart.ts'

const outside = 'https://example.com/model.xlsx', oleObject = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject', office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
const chartPaths = (pack: OfficePackage): readonly string[] => pack.paths.filter((p) => /\/charts\/chart[^/]*\.xml$/.test(p))
const related = (work: ChartAtWork, chart = 0): readonly (readonly [string, string])[] => { const pack = work.pack(), path = chartPaths(pack)[chart]; return path === undefined ? [] : pack.relations(path).map((r) => [r.type.slice(r.type.lastIndexOf('/') + 1), r.external ? r.target : `${r.target.slice(r.target.lastIndexOf('.') + 1)} ${String(pack.has(r.target))}`]) }
const xmlOf = (work: ChartAtWork, chart = 0): string => { const pack = work.pack(); return pack.text(chartPaths(pack)[chart] ?? '') ?? '' }
const bookIn = (work: ChartAtWork): OfficePackage => OfficePackage.open(work.files().workbook ?? new Uint8Array())
const cellIn = (work: ChartAtWork, at: string): string | undefined => new RegExp(`<c r="${at}"[^>]*?(?:/>|>.*?</c>)`).exec(bookIn(work).text('xl/worksheets/sheet1.xml') ?? '')?.[0]
const inCells = (change: (text: string) => string): Alter => inWorkbook((book) => { const path = 'xl/worksheets/sheet1.xml', before = book.text(path) ?? '', next = change(before); if (before === next) throw new Error('No cell was changed'); book.setBytes(path, new TextEncoder().encode(next)) })
const linkedOutside: Alter = (pack, chart) => {
  const own = pack.relations(chart), id = own[0]?.id ?? ''
  pack.setRelations(chart, [{ id, type: oleObject, target: outside, external: true }])
  for (const r of own) pack.remove(r.target)
  inXml((text) => text.replace('<c:autoUpdate val="0"/>', '<c:autoUpdate val="1"/>'))(pack, chart)
}
const formula = inCells((text) => text.replace('<row r="1">', '<row r="1"><c r="A1" t="inlineStr"><is><t>Fiscal Year</t></is></c>').replace('<v>10</v>', '<f>2*50</f><v>100</v>'))
const both = [['deck', chartIn.deck], ['document', chartIn.text]] as const

describe('charts that somebody uploaded', () => {
  it('H09 writes only the cell that an edit changed, and never a formula or a cell beside it', () => {
    const work = chartIn.deck().altered(formula), before = ['A1', 'B2', 'B3', 'A2', 'C2'].map((at) => cellIn(work, at))
    work.run('setSeries', { series: 'B', name: 'Costs' })
    expect(['A1', 'B2', 'B3', 'A2', 'C2'].map((at) => cellIn(work, at))).toEqual(before)
    expect([cellIn(work, 'C1'), work.says().rows[0]]).toEqual([expect.stringContaining('Costs'), ['a', '10', '2']])
  })
  it('H09 H13 asks before it changes a cell whose workbook and chart no longer agree, and then keeps the old cells', () => {
    const work = chartIn.deck().altered(formula), before = bookIn(work).text('xl/worksheets/sheet1.xml')
    expect(work.ask('removeSeries', { series: 'A' })).toMatchObject({ refused: 'would_lose', message: expect.stringContaining('Sheet1!B2') })
    const { undo } = work.run('setChartData', { data: { labels: ['a', 'b'], series: [{ name: 'A', values: [1, 2] }] } }), xml = writeXml(work.files().xml, false)
    expect([bookIn(work).text('xl/worksheets/sheet1.xml'), xml.includes("'Chart data'!$B$2:$B$3"), xml.includes('Sheet1!')]).toEqual([before, true, false])
    expect([undo(), cellIn(work, 'B2')]).toEqual([undefined, expect.stringContaining('2*50')])
  })
  it('H09 keeps the formulas of the columns that move, on the sheet where they were', () => {
    const work = chartIn.deck().altered(inCells((text) => text.replace('<v>2</v>', '<f>B2/5</f><v>2</v>')))
    work.run('removeSeries', { series: 'A' })
    expect([cellIn(work, 'C2'), work.says().rows[0]]).toEqual([expect.stringContaining('B2/5'), ['a', '2']])
  })
  it.each(both)('H09 H13 keeps the link of a chart in a %s to a workbook outside it, also through undo', (_, make) => {
    const work = make().altered(linkedOutside), link = [['oleObject', outside]]
    expect(related(work)).toEqual(link)
    const { undo } = work.run('setChartText', { title: 'New' })
    expect([related(work), xmlOf(work).includes('<c:autoUpdate val="1"/>')]).toEqual([link, true])
    expect([undo(), related(work), related(work.again())]).toEqual([undefined, link, link])
    expect(work.ask('setSeries', { series: 'B', name: 'Costs' })).toMatchObject({ refused: 'would_lose', message: expect.stringContaining('outside this file') })
    const replaced = work.run('setChartData', { data: { labels: ['a'], series: [{ name: 'A', values: [1] }] } })
    expect(related(work)).toEqual([['package', 'xlsx true']])
    expect([replaced.undo(), related(work)]).toEqual([undefined, link])
  })
  it('H09 takes away every table that no longer fits its cells, and leaves no pointer to one', () => {
    const work = chartIn.deck().altered(inWorkbook((book) => {
      const sheet = 'xl/worksheets/sheet1.xml', main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
      const ids = [['A1:B4', ['Label', 'A']], ['C1:C4', ['B']]].map(([ref, names], i) => {
        const path = `xl/tables/table${i + 1}.xml`, columns = [...names].map((name, n) => `<tableColumn id="${n + 1}" name="${name}"/>`).join('')
        book.setBytes(path, new TextEncoder().encode(`<table xmlns="${main}" id="${i + 1}" name="T_${i}" displayName="T_${i}" ref="${String(ref)}"><autoFilter ref="${String(ref)}"/><tableColumns count="${names?.length ?? 0}">${columns}</tableColumns></table>`), 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml')
        return book.relate(sheet, `${office}table`, path)
      })
      book.setBytes(sheet, new TextEncoder().encode((book.text(sheet) ?? '').replace('</worksheet>', `<tableParts count="2">${ids.map((id) => `<tablePart r:id="${id}"/>`).join('')}</tableParts></worksheet>`)))
    }))
    work.run('setChartData', { data: { labels: ['a', 'b'], series: [{ name: 'A', values: [2, 3] }, { name: 'B', values: [3, 4] }] } })
    const book = bookIn(work), named = [...(book.text('xl/worksheets/sheet1.xml') ?? '').matchAll(/<tablePart r:id="([^"]+)"/g)].map((m) => m[1])
    expect(named).toEqual(book.relations('xl/worksheets/sheet1.xml').map((r) => r.id))
  })
  it('H09 gives a cell the new number format and keeps the rest of its look', () => {
    const work = chartIn.deck().altered(inWorkbook((book) => {
      const path = 'xl/styles.xml', text = book.text(path) ?? ''
      book.setBytes(path, new TextEncoder().encode(text.replace('<xf numFmtId="164" fontId="0" fillId="0"', '<xf numFmtId="164" fontId="0" fillId="1"')))
    }))
    work.run('setChartData', { data: { labels: ['a', 'b', 'c'], series: [{ name: 'A', values: [10, 20, 30], format: '0.0%' }, { name: 'B', values: [2, 3, 4] }] } })
    const styles = bookIn(work).text('xl/styles.xml') ?? '', style = Number(/s="(\d+)"/.exec(cellIn(work, 'B2') ?? '')?.[1]), xf = [...(/<cellXfs.*<\/cellXfs>/.exec(styles)?.[0] ?? '').matchAll(/<xf [^>]*>/g)][style]?.[0] ?? '', id = /numFmtId="(\d+)"/.exec(xf)?.[1] ?? ''
    expect([styles.includes(`numFmtId="${id}" formatCode="0.0%"`), xf.includes('fillId="1"'), /s="1"/.test(cellIn(work, 'C2') ?? '')]).toEqual([true, true, true])
  })
  it('H09 writes an error as an error and a word as a word', () => {
    const work = chartIn.deck({ data: { labels: ['#1!', 'b', 'c'], series: [{ name: 'A', values: [10, 20, 30] }] } })
    expect(cellIn(work, 'A2')).toContain('t="inlineStr"')
    const broken = chartIn.deck().altered(inXml((text) => text.replace('<c:v>20</c:v>', '<c:v>#N/A</c:v>')))
    broken.run('setChartData', { data: { labels: ['x', 'b', 'c'], series: [{ name: 'A', values: [1, 2, 3] }] } })
    expect(cellIn(broken, 'B3')).not.toContain('t="e"')
  })
  it('H09 takes the numbers of a removed point out of the workbook, also when another series is longer', () => {
    const work = chartIn.deck({ kind: 'scatter', data: { points: [{ name: 'A', x: [1, 2, 3], y: [11, 22, 33] }, { name: 'B', x: [4, 5, 6], y: [44, 55, 66] }] } })
    work.run('setChartData', { data: { points: [{ name: 'A', x: [1], y: [11] }, { name: 'B', x: [4, 5, 6], y: [44, 55, 66] }] } })
    expect(['A2', 'B2', 'A3', 'B3', 'A4', 'B4'].map((at) => cellIn(work, at)?.includes('<v>') === true)).toEqual([true, true, false, false, false, false])
  })
  it('H01 makes a chart with 140,000 cells', () => {
    const work = chartIn.deck({ data: { labels: Array.from({ length: 10_000 }, (_, i) => `r${i}`), series: Array.from({ length: 14 }, (_, n) => ({ name: `C${n}`, values: [n + 1, ...Array.from({ length: 9_999 }, () => null)] })) } })
    expect(work.says().rows[0]?.slice(0, 2)).toEqual(['r0', '1'])
  }, 60_000)
  it.each(both)('H10 gives a copy in a %s the picture that fills a series, and the style of the chart', (_, make) => {
    const work = make().altered((pack, chart) => {
      const folder = chart.split('/')[0] ?? '', picture = `${folder}/media/example.png`, style = `${folder}/charts/style1.xml`
      pack.setBytes(picture, Uint8Array.from([0x89, 0x50, 0x4e, 0x47]), 'image/png')
      pack.setBytes(style, new TextEncoder().encode('<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" id="102"/>'), 'application/vnd.ms-office.chartstyle+xml')
      pack.relate(chart, 'http://schemas.microsoft.com/office/2011/relationships/chartStyle', style)
      const id = pack.relate(chart, `${office}image`, picture)
      inXml((text) => text.replace(/<c:spPr>.*?<\/c:spPr>/, `<c:spPr><a:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></c:spPr>`))(pack, chart)
    })
    const own = [['chartStyle', 'xml true'], ['image', 'png true'], ['package', 'xlsx true']]
    expect([...related(work)].toSorted()).toEqual(own)
    const { undo } = work.run('copyChart', work.name.startsWith('Slide') ? { to: 'Slide 1' } : { where: 'end' })
    expect([...related(work, 0)].toSorted()).toEqual(own)
    expect([...related(work, 1)].toSorted()).toEqual(own)
    expect([undo(), [...related(work)].toSorted()]).toEqual([undefined, own])
  })
  it('H10 gives a copy on a sheet the style of the chart', () => {
    const work = chartIn.sheet().altered((pack, chart) => { pack.setBytes('xl/charts/style1.xml', new TextEncoder().encode('<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" id="102"/>'), 'application/vnd.ms-office.chartstyle+xml'); pack.relate(chart, 'http://schemas.microsoft.com/office/2011/relationships/chartStyle', 'xl/charts/style1.xml') })
    work.run('copyChart', { to: 'Sheet1!H30' })
    expect([related(work, 0), related(work, 1)]).toEqual([[['chartStyle', 'xml true']], [['chartStyle', 'xml true']]])
  })
  it('H13 carries along what it does not know, in every part of the chart that it writes again', () => {
    const own = (n: number): string => `<c:extLst><c:ext uri="{00000000-0000-0000-0000-00000000000${n}}"><v:own xmlns:v="urn:example" n="${n}"/></c:ext></c:extLst>`
    const work = chartIn.deck({ title: 'Growth' }).altered(inXml((text) => text.replace('</c:title>', `${own(1)}</c:title>`).replace('</c:scaling>', `${own(2)}</c:scaling>`).replace('</c:numCache>', `${own(3)}</c:numCache>`).replace('</c:numRef>', `${own(4)}</c:numRef>`).replace('</c:strRef>', `${own(5)}</c:strRef>`).replace('</c:ser>', `${own(6)}</c:ser>`).replace('</c:cat>', `</c:cat>`)))
    const all = (): readonly boolean[] => [1, 2, 3, 4, 5, 6].map((n) => xmlOf(work).includes(`n="${n}"`)), whole = [true, true, true, true, true, true]
    const { undo } = work.run('setChartText', { legend: 'right' })
    expect(all()).toEqual(whole)
    work.run('setSeries', { series: 'B', name: 'Costs' })
    expect(all()).toEqual(whole)
    expect([undo(), all()]).toEqual([undefined, whole])
  })
  it('H12 follows its cells when the file says twice what its short names mean', () => {
    const work = chartIn.sheet().altered(inXml((text) => text.replaceAll('<c:f>', '<c:f xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">')))
    work.run('renameSheet', { sheet: 'Sheet1', name: 'New' })
    work.run('setCells', { at: 'New!B2', values: [[333]] })
    expect([xmlOf(work).includes('Sheet1'), /New!\$B\$2:\$B\$4.*?<c:v>333<\/c:v>/.test(xmlOf(work))]).toEqual([false, true])
  })
})
