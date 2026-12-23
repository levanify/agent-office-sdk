import { fileWorkers } from '@office/server'
import { bytesOfText, packFiles } from '@office/ooxml'
const fontFolder = new URL('../../draw/fonts/', import.meta.url)
const ns = Object.entries({ office: 'office', style: 'style', text: 'text', table: 'table', draw: 'drawing', fo: 'xsl-fo-compatible', svg: 'svg-compatible', number: 'datastyle', manifest: 'manifest' }).map(([p, n]) => `xmlns:${p}="urn:oasis:names:tc:opendocument:xmlns:${n}:1.0"`).join(' ') + ' xmlns:xlink="http://www.w3.org/1999/xlink"'
const type = 'application/vnd.oasis.opendocument.spreadsheet'
const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const ods = (body: string, styles = '') => packFiles([
  { path: 'mimetype', bytes: bytesOfText(type), squeeze: false },
  { path: 'META-INF/manifest.xml', bytes: bytesOfText(`<manifest:manifest ${ns}><manifest:file-entry manifest:full-path="/" manifest:media-type="${type}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>`), squeeze: true },
  { path: 'content.xml', bytes: bytesOfText(`<office:document-content ${ns}><office:automatic-styles>${auto}</office:automatic-styles><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`), squeeze: true },
  { path: 'styles.xml', bytes: bytesOfText(`<office:document-styles ${ns}><office:styles>${styles}</office:styles></office:document-styles>`), squeeze: true },
  { path: 'Pictures/a.png', bytes: png, squeeze: true },
] as any)
const rows = (n: number, cell: string) => `<table:table><table:table-column/><table:table-row table:number-rows-repeated="${n}"><table:table-cell>${cell}</table:table-cell></table:table-row></table:table>`
const frame = (d: string) => `<draw:frame svg:width="1cm" svg:height="1cm"><draw:image xlink:href="Pictures/a.png"/><svg:desc>${d}</svg:desc></draw:frame>`

const cell = (v: string, more = '') => `<table:table-cell office:value-type="float" office:value="${v}" ${more}/>`
const table = (n: number, inside: string) => `<table:table table:name="S${n}">${inside}</table:table>`
const auto = '<style:style style:name="r" style:family="table-row"><style:table-row-properties style:row-height="30pt"/></style:style><style:style style:name="c" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style>'
const cases: Record<string, () => Uint8Array> = {
  plain: () => ods(table(1, `<table:table-row>${cell('1')}</table:table-row>`)),
  sizedRows: () => ods(Array.from({ length: 200 }, (_, n) => table(n, '<table:table-row table:style-name="r" table:number-rows-repeated="1000"/>'.repeat(1000))).join('')),
  sizedColumns: () => ods(Array.from({ length: 256 }, (_, n) => table(n, '<table:table-column table:style-name="c" table:number-columns-repeated="900"/>'.repeat(18) + `<table:table-row>${cell('1')}</table:table-row>`)).join('')),
  wideMerges: () => ods(table(1, `<table:table-row>${cell('1', 'table:number-columns-spanned="16384"')}</table:table-row>`.repeat(60_000))),
  manyRuns: () => ods(table(1, '<table:table-column/>'.repeat(16_384) + `<table:table-row>${'<table:table-cell/>'.repeat(16_000)}</table:table-row>`.repeat(50))),
  emptyRows: () => ods(table(1, `<table:table-row>${cell('1')}</table:table-row><table:table-row table:number-rows-repeated="1048574"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>`)),
  spaces: () => ods(table(1, `<table:table-row>${'<table:table-cell office:value-type="string"><text:p><text:s text:c="32000"/></text:p></table:table-cell>'.repeat(490)}</table:table-row>`)),
  spacesBig: () => ods(table(1, `<table:table-row><table:table-cell office:value-type="string"><text:p><text:s text:c="999999999"/></text:p></table:table-cell></table:table-row>`)),
  repeated: () => ods(table(1, `<table:table-row table:number-rows-repeated="1000">${cell('1', 'table:number-columns-repeated="16000"')}</table:table-row>`)),
  formulas: () => ods(table(1, `<table:table-row table:number-rows-repeated="190000"><table:table-cell table:formula="of:=[.B1]+1" office:value-type="float" office:value="1"/></table:table-row>`)),
}
const only = process.argv[2]?.split(',')
for (const [name, make] of Object.entries(cases)) {
  if (only !== undefined && !only.includes(name)) continue
  const workers = fileWorkers(fontFolder, (x: unknown) => console.log('ODS note', String(x).slice(0, 200)), { workers: 1, secondsToStart: 300, seconds: 40, megabytes: 1536 })
  const bytes = make()
  await workers.run('begin', { type: 'spreadsheet', from: { kind: 'office', name: 'Old.ods', bytes: cases.plain!() }, now: '2026-12-23T09:00:00.000Z' }, ['acme'])
  const from = performance.now()
  try { const got: any = await workers.run('begin', { type: 'spreadsheet', from: { kind: 'office', name: 'Old.ods', bytes }, now: '2026-12-23T09:00:00.000Z' }, ['acme']); console.log('ODS', name, bytes.length, 'bytes', Math.round(performance.now() - from), 'ms', 'snapshot' in got ? 'opened ' + got.snapshot.length : got.refused + ' ' + got.message.slice(0, 90)) } catch (e) { console.log('ODS', name, 'throws', String(e).slice(0, 200)) }
  await workers.close()
}
process.exit(0)
