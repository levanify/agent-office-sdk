import { isRefusal, type RawEdit, type Refusal } from '@office/core'
import { convertDocument, read, readOffice, snapshotFor, writeOffice } from '@office/doc'
import { bytesOfText, checkPackage, OfficePackage, textOfBytes } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { contextFrom, did, openedFrom, sampleDocument, type OpenDocument } from '../documents/sample-document.ts'

const office = { format: 'office', place: undefined } as const
const damages = [
  ['is empty', () => ''],
  ['ends in the middle', (text: string) => text.slice(0, text.length / 2)],
] as const
function given<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function damaged(file: Uint8Array, path: string, damage: (text: string) => string): Uint8Array {
  const pack = OfficePackage.open(file),
    whole = pack.bytes(path)
  if (whole === undefined) throw new Error(`There is no ${path}`)
  pack.setBytes(path, bytesOfText(damage(textOfBytes(whole))))
  return pack.save()
}
function withProperties(file: Uint8Array): Uint8Array {
  const pack = OfficePackage.open(file),
    kinds = 'http://schemas.openxmlformats.org'
  pack.setBytes(
    'docProps/core.xml',
    bytesOfText(
      `<?xml version="1.0"?><cp:coreProperties xmlns:cp="${kinds}/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:modified></cp:coreProperties>`,
    ),
    'application/vnd.openxmlformats-package.core-properties+xml',
  )
  pack.setBytes(
    'docProps/app.xml',
    bytesOfText(
      `<?xml version="1.0"?><Properties xmlns="${kinds}/officeDocument/2006/extended-properties"><Application>Other</Application><Company>One</Company></Properties>`,
    ),
    'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  )
  pack.relate('', `${kinds}/package/2006/relationships/metadata/core-properties`, 'docProps/core.xml')
  pack.relate('', `${kinds}/officeDocument/2006/relationships/extended-properties`, 'docProps/app.xml')
  return pack.save()
}
const chart: RawEdit = {
  edit: 'addChart',
  where: { after: 'Summary' },
  kind: 'column',
  title: 'Cloud and devices',
  data: { labels: ['2024', '2025'], series: [{ name: 'Cloud', values: [10, 20] }] },
}
function withChart(): Uint8Array {
  const file = openedFrom(sampleDocument())
  did(file, [chart], contextFrom('c'))
  const styled = OfficePackage.open(given(writeOffice(file.reader, { ...office, copy: 'full' })).bytes),
    path = styled.paths.find((p) => /^word\/charts\/[^/]*\.xml$/.test(p)) ?? ''
  styled.setBytes(
    'word/charts/colors9.xml',
    bytesOfText(
      '<?xml version="1.0"?><cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" meth="cycle" id="10"/>',
    ),
    'application/vnd.ms-office.chartcolorstyle+xml',
  )
  styled.relate(
    path,
    'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
    'word/charts/colors9.xml',
  )
  return styled.save()
}
const uploaded = (bytes: Uint8Array): OpenDocument => openedFrom(given(readOffice(bytes, 'Plan.docx')).snapshot)
const words = (file: OpenDocument, role: 'editor' | 'viewer'): string =>
  JSON.stringify(read(file.reader, { what: 'content', place: undefined, after: undefined, limit: 500, role }))
const chartPath = (file: Uint8Array): string =>
  OfficePackage.open(file).paths.find((p) => /^word\/charts\/(?!colors)[^/]*\.xml$/.test(p)) ?? ''

it('F09 makes a clean copy without a link from a chart to a part that it leaves out, and keeps the chart colours [cap:DO-67]', () => {
  const pack = OfficePackage.open(withChart()),
    unknown = 'http://example.com/relationships/notes'
  pack.setBytes('word/notes9.xml', bytesOfText('<notes>Left out</notes>'), 'application/vnd.example.notes+xml')
  pack.relate(chartPath(pack.save()), unknown, 'word/notes9.xml')
  const clean = OfficePackage.open(
      given(writeOffice(uploaded(pack.save()).reader, { ...office, copy: 'clean' })).bytes,
    ),
    charts = clean.paths.filter((p) => clean.text(p)?.includes('<c:chartSpace')),
    links = charts.flatMap((p) => clean.relations(p))
  expect(charts).toHaveLength(1)
  expect(links.filter((r) => r.type === unknown || !clean.paths.includes(r.target))).toEqual([])
  expect(checkPackage(clean)).toEqual([])
  expect(clean.paths.filter((p) => clean.text(p)?.includes('Left out'))).toEqual([])
  expect(links.map((r) => clean.text(r.target)?.includes('<cs:colorStyle'))).toContain(true)
})
it('F09 brings the picture of an outline into a clean copy with its link [cap:DO-67]', () => {
  const pack = OfficePackage.open(
      given(writeOffice(openedFrom(sampleDocument()).reader, { ...office, copy: 'full' })).bytes,
    ),
    main = 'word/document.xml',
    id = pack.relations(main).find((r) => r.type.endsWith('/image'))?.id ?? '',
    line = `<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:rect style="width:90pt;height:40pt"><v:stroke r:id="${id}"/></v:rect></w:pict></w:r></w:p>`
  expect(id).not.toBe('')
  pack.setBytes(main, bytesOfText((pack.text(main) ?? '').replace(/<w:p[ >]/, (found) => `${line}${found}`)))
  const clean = OfficePackage.open(
      given(writeOffice(uploaded(pack.save()).reader, { ...office, copy: 'clean' })).bytes,
    ),
    drawn = /<v:stroke [^>]*r:id="([^"]*)"/.exec(clean.text(main) ?? '')?.[1]
  expect(checkPackage(clean)).toEqual([])
  expect(clean.relations(main).find((r) => r.id === drawn)?.type).toMatch(/\/image$/)
})
it.each(damages)(
  'F07 opens a document whose chart %s for everybody, and names the damaged part where a clean copy is refused',
  (_what, damage) => {
    const whole = withChart()
    for (const path of [chartPath(whole), 'word/charts/colors9.xml']) {
      const file = uploaded(damaged(whole, path, damage))
      expect(words(file, 'editor')).toContain('By segment')
      expect(words(openedFrom(snapshotFor(file.reader, 'viewer')), 'viewer')).toContain('By segment')
      did(file, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Added later' }] }], contextFrom('d'))
      const full = OfficePackage.open(given(writeOffice(file.reader, { ...office, copy: 'full' })).bytes)
      expect(full.text('word/document.xml')).toContain('Added later')
      expect(full.text(path)).toBe(damage(OfficePackage.open(whole).text(path) ?? ''))
      const html = given(convertDocument(file.reader, 'html', { copy: 'clean' }))
      expect(textOfBytes(html.bytes)).toContain('Added later')
      expect(html.notes.join(' ')).toMatch(/Charts/)
      if (path !== chartPath(whole)) {
        expect(
          checkPackage(OfficePackage.open(given(writeOffice(file.reader, { ...office, copy: 'clean' })).bytes)),
        ).toEqual([])
        continue
      }
      for (const refused of [
        writeOffice(file.reader, { ...office, copy: 'clean' }),
        convertDocument(file.reader, 'doc', { copy: 'clean' }),
      ]) {
        expect(refused).toHaveProperty('refused', 'invalid')
        expect(refused).toHaveProperty('message', expect.stringContaining(path))
        expect(refused).toHaveProperty('message', expect.stringContaining('the file as it was uploaded'))
      }
    }
  },
)
it.each(damages)('F07 renames and copies a document whose list of properties %s', (_what, damage) => {
  const file = uploaded(damaged(withChart(), 'docProps/core.xml', damage))
  for (const format of ['html', 'rtf', 'odt', 'doc'] as const)
    expect(given(convertDocument(file.reader, format, { copy: 'full' })).bytes.length).toBeGreaterThan(0)
  expect(given(convertDocument(file.reader, 'html', { copy: 'full' })).notes).toContain(
    'Only the title was kept from the document properties.',
  )
  did(file, [{ edit: 'rename', title: 'New name' }], contextFrom('d'))
  const full = OfficePackage.open(given(writeOffice(file.reader, { ...office, copy: 'full' })).bytes)
  expect(full.text('docProps/core.xml')).toContain('New name')
  expect(checkPackage(full)).toEqual([])
  expect(words(uploaded(full.save()), 'editor')).toContain('By segment')
})
it.each(damages)(
  'F07 changes and saves a workbook whose lists of properties %s, and leaves them as they came',
  (_what, damage) => {
    let count = 0
    const host = {
        context: () => ({
          now: '2026-12-23T13:00:00.000Z',
          author: 'u_1',
          ids: { next: () => `item${++count}` },
          linked: () => undefined,
          upload: () => undefined,
        }),
      },
      first = workbooks.create('Plan', host)
    given(first.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[7]] }]))
    const whole = withProperties(given(first.exportOffice()).bytes)
    for (const path of ['docProps/core.xml', 'docProps/app.xml']) {
      const file = damaged(whole, path, damage),
        session = given(workbooks.importOffice(file, 'Plan.xlsx', host))
      given(
        session.edit([
          { edit: 'addSheet', name: 'Second' },
          { edit: 'setCells', at: 'Second!A1', values: [[8]] },
        ]),
      )
      const saved = given(session.exportOffice()).bytes
      expect(OfficePackage.open(saved).text(path)).toBe(OfficePackage.open(file).text(path))
      const again = given(workbooks.importOffice(saved, 'Plan.xlsx', host))
      expect(textOfBytes(given(again.exportDelimited('csv', 'Second')).bytes).trim()).toBe('8')
    }
  },
)
