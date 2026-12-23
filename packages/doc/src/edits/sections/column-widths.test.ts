import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents } from '../../public.ts'

const host = { context: shelfContext }
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function sheet() {
  const file = documents.create('Side notes', host)
  const margins = { left: 72, right: 72, top: 60, bottom: 60 }
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Cover' }, { paragraph: 'Annex' }] },
      { edit: 'setSection', section: 'all', paper: { width: 594, height: 842 }, margins },
      { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section' },
    ]),
  )
  return file
}
type Sheet = ReturnType<typeof sheet>
const columns = (file: Sheet, section = 'section 2') =>
  done(file.read({ what: 'object', place: `Page setup of ${section}` })).objects?.[0]?.documentSection?.columns
const wide = [
  { width: 130, after: 20 },
  { width: 300, after: 0 },
]
const unequal = {
  edit: 'setSection' as const,
  section: 'section 2',
  columns: [{ width: 130, after: 20 }, { width: 300 }],
}

it('W04 sets a narrow column beside a wide one in one section and keeps both through undo, redo and DOCX [cap:DO-20]', () => {
  const file = sheet()
  const one = [{ width: 450, after: 0 }]
  expect(isRefusal(file.edit([unequal]))).toBe(false)
  expect(columns(file)).toEqual(wide)
  expect(columns(file, 'section 1')).toEqual(one)
  done(file.undo())
  expect(columns(file)).toEqual(one)
  done(file.redo())
  const copy = done(documents.importOffice(done(file.exportOffice()).bytes, 'Notes.docx', host))
  expect(columns(copy)).toEqual(wide)
  done(copy.edit([{ edit: 'setSection', section: 'section 2', columns: 2, between: 30 }]))
  expect(columns(copy)).toEqual([
    { width: 210, after: 30 },
    { width: 210, after: 0 },
  ])
})
it('W04 refuses column widths that do not fit or are given twice and changes nothing [cap:DO-20]', () => {
  const file = sheet()
  expect(isRefusal(file.edit([unequal]))).toBe(false)
  for (const wrong of [
    { columns: [{ width: 300, after: 20 }, { width: 200 }] },
    { columns: [{ width: 10, after: 20 }, { width: 200 }] },
    { columns: [{ width: 130 }, { width: 300 }], between: 12 },
    { columns: [] },
  ])
    expect(file.edit([{ edit: 'setSection', section: 'section 2', ...wrong }])).toHaveProperty('refused', 'invalid')
  expect(columns(file)).toEqual(wide)
})
