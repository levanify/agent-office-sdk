import { isRefusal, LocalSession } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, childrenOf, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, openSnapshot, read, documentPages } from '../public.ts'
import { done, fonts, main } from './section-widths.cases.ts'
const host = {
  context: () => ({
    ...shelfContext(),
    upload: (id: string) =>
      id === 'u_plot'
        ? Uint8Array.from(
            atob(
              'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
            ),
            (c) => c.charCodeAt(0),
          )
        : undefined,
  }),
}
const picture = 'picture 1'
function placed() {
  const file = documents.create('Pictured', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'Cover' }, { paragraph: 'Prices moved across all regions during the quarter.' }],
      },
      {
        edit: 'setSection',
        section: 'all',
        paper: { width: 320, height: 260 },
        margins: { left: 24, right: 24, top: 24, bottom: 24 },
      },
      {
        edit: 'addPicture',
        where: { in: 'paragraph 2', behind: 'Prices' },
        upload: 'u_plot',
        description: 'Chart sample',
        width: 80,
        height: 60,
      },
      { edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 2' } },
    ]),
  )
  return file
}
function image(file: ReturnType<typeof placed>) {
  const items = done(file.read({ what: 'object', place: picture })).objects ?? []
  const entry = items.find((o) => o.kind === 'picture')
  if (entry === undefined) throw Error('No picture')
  return entry
}
it('W01 inspects the paragraph and dimensions of an inline picture after resizing and DOCX reopen [cap:DO-37]', () => {
  const file = placed()
  const initial = image(file)
  const paragraph = initial.id.split('/d')[0]
  expect(initial).toMatchObject({ documentPicture: { paragraph, width: 80, height: 60, wrap: 'inline', rotation: 0 } })
  done(file.edit([{ edit: 'setPosition', shapes: [initial.id], width: 120 }]))
  expect(image(file)).toMatchObject({ id: initial.id, documentPicture: { width: 120, height: 90, paragraph } })
  const old = done(
    read(openSnapshot(done(file.save())), {
      what: 'object',
      place: picture,
      historyDisplay: '2026-12-19',
      role: 'editor',
      after: undefined,
      limit: 10,
    }),
  )
  expect(old.objects?.find((o) => o.kind === 'picture')).not.toHaveProperty('documentPicture')
  const bytes = done(file.exportOffice()).bytes
  const copy = done(documents.importOffice(bytes, 'Pictured.docx', host))
  expect(image(copy)).toMatchObject({
    text: 'Chart sample',
    documentPicture: { width: 120, height: 90, wrap: 'inline' },
  })
  done(file.undo())
  expect(image(file)).toEqual(initial)
})
it('W01 reserves rotated crop bounds after a page break and returns the same picture to inline [cap:CMD-DOCUMENT-SET-POSITION] [cap:DO-38]', () => {
  const file = placed(),
    initial = image(file)
  const session = new LocalSession(doc, done(file.save()), host)
  const wrap = (value: string) => ({ edit: 'setPosition', shapes: [initial.id], wrap: value })
  expect(
    isRefusal(
      session.applyBatch([
        { edit: 'cropPicture', picture: initial.id, left: 0.25 },
        { ...wrap('square'), rotation: 45 },
      ]),
    ),
  ).toBe(false)
  const current = () => done(documents.open(done(session.save()), host))
  const pages = () => documentPages(openSnapshot(done(session.save())), fonts)
  expect(image(current())).toMatchObject({
    id: initial.id,
    documentPicture: { width: 60, height: 60, wrap: 'square', crop: { left: 0.25 }, rotation: 45 },
  })
  const layout = pages()
  expect(layout.drawingsOn(0)).toHaveLength(0)
  expect(layout.drawingsOn(1)[0]).toMatchObject({ floating: true, frame: { width: 60, height: 60 } })
  const projected = 60 * Math.SQRT2
  expect(layout.linesOn(1)[0]?.x).toBeGreaterThanOrEqual(24 + projected - 0.01)
  const bytes = done(current().exportOffice()).bytes
  const body = child(OfficePackage.open(bytes).xml(main), 'w:body')
  if (!body) throw Error('Missing Word body')
  const anchor = [...everyElement(body)].find((e) => e.name === 'wp:anchor')
  expect(child(anchor, 'wp:positionV')?.attributes['relativeFrom']).toBe('paragraph')
  expect(childrenOf(anchor, 'wp:wrapSquare')).toHaveLength(1)
  expect(child(anchor, 'wp:extent')?.attributes).toMatchObject({ cx: '762000', cy: '762000' })
  const copy = done(documents.importOffice(bytes, 'Wrapped.docx', host))
  expect(image(copy)).toMatchObject({ documentPicture: { width: 60, height: 60, wrap: 'square', rotation: 45 } })
  done(session.applyBatch([wrap('topBottom')]))
  expect(pages().linesOn(1)[0]?.top).toBeGreaterThanOrEqual(24 + projected - 0.01)
  done(session.applyBatch([wrap('inline')]))
  expect(pages().drawingsOn(1)[0]?.floating).toBe(false)
  done(session.undo())
  expect(image(current())).toMatchObject({ documentPicture: { wrap: 'topBottom' } })
})
