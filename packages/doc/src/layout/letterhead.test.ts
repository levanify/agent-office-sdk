import { shelfContext } from '@office/draw'
import { OfficePackage, child, everyElement, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'
import { done, main } from './section-widths.cases.ts'
const logo = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='),
  (c) => c.charCodeAt(0),
)
const paper = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='),
  (c) => c.charCodeAt(0),
)
const host = {
  context: () => ({
    ...shelfContext(),
    upload: (id: string) => (id === 'u_logo' ? logo : id === 'u_stamp' ? paper : undefined),
  }),
}
const base = { edit: 'setHeaderFooter', section: 'all', kind: 'header', pages: 'all' } as const
function check(file: ReturnType<typeof documents.create>, marked: boolean) {
  const bytes = done(file.exportOffice()).bytes
  const pack = OfficePackage.open(bytes)
  const sect = child(child(pack.xml(main), 'w:body'), 'w:sectPr')
  const header = pack.relations(main).find((r) => r.id === child(sect, 'w:headerReference')?.attributes['r:id'])
  if (!header) throw Error('Missing header relationship')
  const root = pack.xml(header.target)
  if (!root) throw Error('Missing header')
  const nodes = [...everyElement(root)]
  expect(nodes.filter((n) => n.name === 'w:tbl').map(textOf)).toEqual(['Letterhead'])
  expect(nodes.some((n) => n.name === 'w:instrText' && textOf(n).trim() === 'PAGE')).toBe(true)
  const media = nodes
    .filter((n) => n.name === 'a:blip')
    .map((blip) => {
      const link = pack.relations(header.target).find((r) => r.id === blip.attributes['r:embed'])
      if (!link || link.external) throw Error('Missing internal picture')
      return pack.bytes(link.target)
    })
  expect(media).toHaveLength(marked ? 2 : 1)
  expect(media).toContainEqual(logo)
  if (marked) expect(media).toContainEqual(paper)
  const names = nodes.filter((n) => n.name === 'wp:docPr')
  expect(new Set(names.map((n) => n.attributes['id'])).size).toBe(names.length)
  expect(names.map((n) => n.attributes['descr'])).toContain('Company logo')
  return done(documents.importOffice(bytes, 'Letterhead.docx', host))
}
it('W05 retains a letterhead table, image and page field through watermark replacement and removal [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', () => {
  const file = documents.create('Letterhead', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Body' }] },
      {
        ...base,
        content: [
          { table: { headingRows: 1, totalRow: false, content: [['Letterhead']] } },
          { picture: { upload: 'u_logo', description: 'Company logo', width: 36 } },
          { paragraph: [{ field: 'page' }] },
        ],
      },
    ]),
  )
  const original = check(file, false)
  const edit = original.edit([
    {
      ...base,
      content: { watermark: { kind: 'image', description: 'Security tint', upload: 'u_stamp', opacity: 0.2 } },
    },
  ])
  expect(edit).not.toHaveProperty('refused')
  const stamped = check(original, true)
  done(stamped.edit([{ ...base, content: { watermark: { kind: 'text', text: 'FINAL', opacity: 0.4 } } }]))
  const replaced = check(stamped, false)
  done(replaced.edit([{ ...base, content: { watermark: null } }]))
  check(replaced, false)
})
