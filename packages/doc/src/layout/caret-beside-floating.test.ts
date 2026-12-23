import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documentPages, documents, openSnapshot } from '../public.ts'
import { done, fonts } from './section-widths.cases.ts'

const picture =
  'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='
const host = {
  context: () => ({ ...shelfContext(), upload: () => Uint8Array.from(atob(picture), (c) => c.charCodeAt(0)) }),
}

it('W01 puts the caret where typing goes in when a paragraph starts with a picture in front of its text [cap:DO-38]', () => {
  const file = documents.create('Floating', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Old Prices moved.' }] },
      {
        edit: 'addPicture',
        where: { in: 'paragraph 1', behind: 'Old ' },
        upload: 'u_plot',
        description: 'Sample',
        width: 80,
        height: 60,
      },
    ]),
  )
  const id = done(file.read({ what: 'object', place: 'picture 1' })).objects?.find((o) => o.kind === 'picture')?.id
  if (id === undefined) throw Error('No picture')
  done(
    file.edit([
      { edit: 'setPosition', shapes: [id], wrap: 'front' },
      { edit: 'replaceText', find: 'Old ', replacement: '', matchCase: true, wholeWords: false },
    ]),
  )
  const reader = openSnapshot(done(file.save())),
    pages = documentPages(reader, fonts),
    block = reader.blocks.find((b) => reader.inline(b.element).text.includes('Prices'))
  if (block === undefined) throw Error('No paragraph')
  const { text } = reader.inline(block.element),
    x = (offset: number) => pages.caretAt({ block: block.id, offset })?.x
  expect(text.indexOf('Prices')).toBe(1)
  const start = pages.linesOn(0)[0]?.x
  expect(start).toBeDefined()
  expect([x(0), x(1)]).toEqual([start, start])
  expect(x(text.length)).toBeGreaterThan(start ?? 0)
})
