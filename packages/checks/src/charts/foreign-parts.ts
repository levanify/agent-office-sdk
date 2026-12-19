import { canonicalXml, OfficePackage } from '@office/ooxml'
import { inWorkbook, inXml, type Alter } from './uploaded-chart.ts'

export const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/', outside = 'https://example.com/model.xlsx'
const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', sheet = 'xl/worksheets/sheet1.xml', bytes = (text: string): Uint8Array => new TextEncoder().encode(text)
export const linkedOutside: Alter = (pack, chart) => {
  const own = pack.relations(chart), id = own[0]?.id ?? ''
  pack.setRelations(chart, [{ id, type: `${office}oleObject`, target: outside, external: true }])
  for (const r of own) pack.remove(r.target)
  inXml((text) => text.replace('<c:autoUpdate val="0"/>', '<c:autoUpdate val="1"/>'))(pack, chart)
}
export const inCells = (change: (text: string) => string): Alter => inWorkbook((book) => { const before = book.text(sheet) ?? '', next = change(before); if (before === next) throw new Error('No cell was changed'); book.setBytes(sheet, bytes(next)) })
export const withTables = (tables: readonly (readonly [string, readonly string[]])[]): Alter => inWorkbook((book) => {
  const ids = tables.map(([ref, names], i) => {
    const path = `xl/tables/table${i + 1}.xml`, columns = names.map((name, n) => `<tableColumn id="${n + 1}" name="${name}"/>`).join('')
    book.setBytes(path, bytes(`<table xmlns="${main}" id="${i + 1}" name="T_${i}" displayName="T_${i}" ref="${ref}"><autoFilter ref="${ref}"/><tableColumns count="${names.length}">${columns}</tableColumns></table>`), 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml')
    return book.relate(sheet, `${office}table`, path)
  })
  book.setBytes(sheet, bytes((book.text(sheet) ?? '').replace('</worksheet>', `<tableParts count="${ids.length}">${ids.map((id) => `<tablePart r:id="${id}"/>`).join('')}</tableParts></worksheet>`)))
})
const closings = ['</c:title>', '</c:scaling>', '</c:numCache>', '</c:numRef>', '</c:strRef>', '</c:ser>'] as const
export const ownNote = (n: number): string => `<c:extLst><c:ext uri="{00000000-0000-0000-0000-00000000000${n}}"><v:own xmlns:v="urn:example" n="${n}"/></c:ext></c:extLst>`
export const withNotes = (wanted: readonly number[] = [1, 2, 3, 4, 5, 6]): Alter => inXml((text) => wanted.reduce((all, n) => { const closing = closings[n - 1] ?? '</c:ser>'; return all.replace(closing, `${ownNote(n)}${closing}`) }, text))
export const notesIn = (text: string): readonly string[] => [...text.matchAll(/<\w+:own [^>]*n="(\d)"/g)].map((m) => m[1] ?? '').toSorted()
export const bookOf = (files: { readonly workbook?: Uint8Array | undefined }): OfficePackage | undefined => (files.workbook === undefined ? undefined : OfficePackage.open(files.workbook))
export const formulasIn = (book: OfficePackage | undefined): readonly string[] => [...(book?.text(sheet) ?? '').matchAll(/<c r="([A-Z]+\d+)"[^>]*>\s*<f>([^<]*)<\/f>/g)].map((m) => `${m[1] ?? ''}=${m[2] ?? ''}`)
const declaration = / xmlns:(\w+)="[^"]*"/g
const namesApart = (text: string): string => `${[...new Set([...text.matchAll(declaration)].flatMap(([said, prefix = '']) => (text.includes(`<${prefix}:`) || text.includes(` ${prefix}:`) ? [said] : [])))].toSorted().join('')}\n${text.replace(declaration, '')}`
const withoutIds = (pack: OfficePackage, path: string, text: string): string => pack.relations(path).reduce((all, r) => all.replaceAll(`"${r.id}"`, `"${r.target}"`), text)
export const namedParts = (pack: OfficePackage): string => pack.paths.toSorted().map((path) => {
  const text = /\.(?:xml|rels)$/.test(path) ? pack.text(path) : undefined
  if (text === undefined) return `${path} ${pack.bytes(path)?.length ?? 0}`
  return `${path}\n${path.endsWith('.rels') ? [...text.matchAll(/ (?:Type|Target|TargetMode)="[^"]*"/g)].map((m) => m[0]).toSorted().join('') : withoutIds(pack, path, namesApart(canonicalXml(text)))}`
}).join('\n')
