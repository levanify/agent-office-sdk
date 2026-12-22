import { isRefusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, everyElement, mapElements, OfficePackage, unpackFiles, withAttributes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot, documentPages } from '../public.ts'
import { done, fonts, main } from './section-widths.cases.ts'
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
    ]),
  )
  return file
}
it('W01 preserves the embedded PNG while changing front and behind stacking across DOCX saves [cap:DO-37] [cap:DO-38]', () => {
  const file = sample()
  let previous: number | undefined
  for (const wrap of ['front', 'behind'] as const) {
    done(file.edit([{ edit: 'setPosition', shapes: [picture], wrap }]))
    const raw = done(file.exportOffice()).bytes
    const media = [...unpackFiles(raw)].filter(([name]) => name.startsWith('word/media/')).map(([, b]) => [...b])
    expect(media).toEqual([[...bytes]])
    const body = child(OfficePackage.open(raw).xml(main), 'w:body')
    if (!body) throw Error('Missing Word body')
    const anchor = [...everyElement(body)].find((e) => e.name === 'wp:anchor')
    expect(anchor?.attributes['behindDoc']).toBe(wrap === 'behind' ? '1' : '0')
    expect(child(anchor, 'wp:wrapNone')).toBeDefined()
    const copy = done(documents.importOffice(raw, 'Stack.docx', host))
    const geometry = done(copy.read({ what: 'object', place: picture })).objects?.find(
      (o) => o.kind === 'picture',
    )?.documentPicture
    expect(geometry).toMatchObject({ width: 80, height: 40, wrap })
    const x = documentPages(openSnapshot(done(copy.save())), fonts).linesOn(0)[0]?.x
    expect(x).toBeDefined()
    if (previous !== undefined) expect(x).toBe(previous)
    previous = x
  }
})
it('W01 refuses a locked picture or ambiguous page offsets without altering the file [cap:DO-38]', () => {
  const file = sample()
  const before = done(file.save())
  const move = { edit: 'setPosition', shapes: [picture], wrap: 'square' } as const
  for (const target of [
    { ...move, shapes: [picture], moveX: 12 },
    { ...move, shapes: [picture, picture] },
  ]) {
    expect(file.edit([target])).toHaveProperty('refused', 'invalid')
    expect(done(file.save())).toEqual(before)
  }
  const pack = OfficePackage.open(done(file.exportOffice()).bytes),
    root = pack.xml(main)
  if (!root) throw Error('Missing document')
  pack.setXml(
    main,
    mapElements(root, (e) => (e.name === 'a:graphicFrameLocks' ? withAttributes(e, { noMove: '1' }) : e)),
  )
  const locked = done(documents.importOffice(pack.save(), 'Locked.docx', host))
  const saved = done(locked.save())
  expect(locked.edit([{ ...move, shapes: [picture] }])).toHaveProperty('refused', 'not_allowed')
  expect(isRefusal(locked.read({ what: 'object', place: picture }))).toBe(false)
  expect(done(locked.save())).toEqual(saved)
})
