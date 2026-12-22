import { shelfContext } from '@office/draw'
import { child, everyElement, mapElements, OfficePackage, withAttributes, withChildren } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'
import { done, main } from './section-widths.cases.ts'

const logo = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='),
  (c) => c.charCodeAt(0),
)
const host = { context: () => ({ ...shelfContext(), upload: () => logo }) }
const base = { edit: 'setHeaderFooter', section: 'all', kind: 'header', pages: 'all' } as const
const replace = { ...base, content: { watermark: { kind: 'text', text: 'Internal', opacity: 0.3 } } } as const

function header(pack: OfficePackage) {
  const section = child(child(pack.xml(main), 'w:body'), 'w:sectPr')
  const link = pack.relations(main).find((r) => r.id === child(section, 'w:headerReference')?.attributes['r:id'])
  if (!link) throw Error('Missing active header')
  const root = pack.xml(link.target)
  if (!root) throw Error('Missing header content')
  return { root, path: link.target }
}
function imported(kind: 'front' | 'mixed' | 'external') {
  const file = documents.create('Report', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Results' }] },
      {
        ...base,
        content: { watermark: { kind: 'image', upload: 'u_logo', description: 'Original logo', opacity: 1 } },
      },
    ]),
  )
  const pack = OfficePackage.open(done(file.exportOffice()).bytes)
  const { root, path } = header(pack)
  pack.setXml(
    path,
    mapElements(root, (e) => {
      if (kind === 'front' && e.name === 'wp:anchor') return withAttributes(e, { behindDoc: 0 })
      if (kind === 'external' && e.name === 'wp:docPr') return withAttributes(e, { name: 'Imported logo' })
      const drawing = child(e, 'w:drawing')
      if (kind !== 'mixed' || e.name !== 'w:r' || !drawing) return e
      const extra = mapElements(drawing, (n) =>
        n.name === 'wp:docPr' || n.name === 'pic:cNvPr' ? withAttributes(n, { name: 'Imported logo', id: '783' }) : n,
      )
      return withChildren(e, [...e.children, extra])
    }),
  )
  if (kind === 'external')
    pack.setRelations(
      path,
      pack.relations(path).map((r) => ({ ...r, external: true, target: 'https://example.org/logo.png' })),
    )
  return done(documents.importOffice(pack.save(), 'Report.docx', host))
}
it('W05 keeps a foreground image with the same name as the watermark [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', () => {
  const file = imported('front')
  done(file.edit([replace]))
  const reopened = done(documents.importOffice(done(file.exportOffice()).bytes, 'Marked.docx', host))
  const pack = OfficePackage.open(done(reopened.exportOffice()).bytes)
  const { root, path } = header(pack)
  const frames = [...everyElement(root)].filter((e) => e.name === 'wp:anchor')
  expect(frames.map((e) => e.attributes['behindDoc'])).toEqual(['0', '1'])
  expect(child(frames[0], 'wp:docPr')?.attributes['descr']).toBe('Original logo')
  const picture = [...everyElement(root)].find((e) => e.name === 'a:blip')
  const rel = pack.relations(path).find((r) => r.id === picture?.attributes['r:embed'])
  expect(rel?.external).toBe(false)
  expect(pack.bytes(rel?.target ?? '')).toEqual(logo)
})
it('W05 refuses to replace a mixed drawing run or copy an external logo without changing the document [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', () => {
  for (const kind of ['external', 'mixed'] as const) {
    const file = imported(kind)
    const before = done(file.save())
    expect(file.edit([replace])).toHaveProperty('refused', 'invalid')
    expect(done(file.save())).toEqual(before)
  }
})
