import { isRefusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, everyElement, OfficePackage, unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot, read, writeDocument } from '../public.ts'
import { done, main } from '../layout/section-widths.cases.ts'
const bytes = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='),
  (c) => c.charCodeAt(0),
)
const host = { context: () => ({ ...shelfContext(), upload: (id: string) => (id === 'u_plot' ? bytes : undefined) }) }
const picture = 'picture 1'
function sample() {
  const file = documents.create('Comparison', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'One line' }] },
      {
        edit: 'addPicture',
        where: { in: 'paragraph 1' },
        upload: 'u_plot',
        description: 'Sample',
        width: 80,
        height: 40,
      },
      { edit: 'cropPicture', picture, left: 0.25 },
      { edit: 'setPosition', shapes: [picture], wrap: 'square', rotation: 45 },
    ]),
  )
  return file
}
it('W01 keeps visible picture geometry in filtered document reads while withholding crop margins [cap:DO-37] [cap:DO-38]', () => {
  const file = sample()
  const raw = done(file.exportOffice()).bytes
  const copy = done(documents.importOffice(raw, 'Numeric.docx', host))
  for (const entry of [copy, file]) {
    const doc = openSnapshot(done(entry.save()))
    for (const role of ['viewer', 'commenter', 'owner'] as const) {
      const reply = read(doc, { what: 'object', place: picture, role, after: undefined, limit: 5 })
      expect(isRefusal(reply)).toBe(false)
      const item = done(reply).objects?.find((o) => o.kind === 'picture')
      expect(item?.documentPicture).toMatchObject({
        width: 60,
        height: 40,
        rotation: 45,
        wrap: 'square',
        crop: { left: role === 'owner' ? 0.25 : 0 },
      })
    }
  }
})
it('W01 preserves numeric drawing references in clean DOCX without uploading the cropped source [cap:DO-37] [cap:DO-38]', () => {
  const doc = openSnapshot(done(sample().save()))
  const clean = writeDocument(doc, { copy: 'clean' }).bytes
  const media = [...unpackFiles(clean)].filter(([path]) => path.startsWith('word/media/'))
  expect(media).toHaveLength(1)
  expect(media[0]?.[1]).not.toEqual(bytes)
  const body = child(OfficePackage.open(clean).xml(main), 'w:body')
  if (!body) throw Error('Missing Word body')
  const names = [...everyElement(body)].filter((e) => e.name === 'wp:docPr' || e.name === 'pic:cNvPr')
  expect(names).toHaveLength(2)
  for (const name of names) expect(name.attributes['id']).toMatch(/^\d+$/)
})
