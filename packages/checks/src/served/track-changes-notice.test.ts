import { isRefusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { joinedTypes, type Served } from '@office/server'
import { beforeAll, expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { inOffice } from '../server/changed-in-office.ts'

const notice = 'Track Changes is on in this file, but changes made here are saved without marks',
  whole = { title: 'Report', copy: 'full', place: undefined } as const,
  words = { edit: 'setText', at: 'paragraph 1', text: 'Five units sold' }
let word: Served

function arrived(setting: string) {
  const made = word.open(word.empty('Report')).writeOffice({ ...whole, format: 'office' })
  if (isRefusal(made)) throw new Error(made.message)
  const bytes = inOffice(made.bytes, (text, path) =>
      path === 'word/settings.xml' ? text.replace(/<w:zoom[^>]*>/, `$&${setting}`) : text,
    ),
    read = word.readOffice(bytes, 'Report.docx')
  if (isRefusal(read)) throw new Error(read.message)
  return { notes: read.notes, file: word.open(read.snapshot) }
}
const opened = (file: ReturnType<typeof arrived>['file'], role: 'editor' | 'viewer') =>
  file.read({ what: 'outline', place: undefined, limit: 5, after: undefined, role })

beforeAll(async () => {
  const found = (await joinedTypes(fontFolder)).find((type) => type.name === 'document')
  if (found === undefined) throw new Error('Missing document engine')
  word = found
})
it('W07 tells whoever opens a Word file with Track Changes on that changes here carry no marks [cap:DO-60]', () => {
  const { notes, file } = arrived('<w:trackRevisions/>')
  expect(notes).toContain(notice)
  expect(opened(file, 'editor')).toMatchObject({ notes: expect.arrayContaining([notice]) })
  expect(opened(file, 'viewer')).not.toMatchObject({ notes: expect.arrayContaining([notice]) })
})
it('W07 says it after an edit that leaves no mark, and not after a marked change, a decision or a comment [cap:DO-60]', () => {
  const { file } = arrived('<w:trackRevisions/>'),
    marked = [
      { ...words, tracked: true },
      { edit: 'setTextStyle', at: 'paragraph 1', style: { bold: true }, tracked: true },
      { edit: 'reviewChanges', changes: 'all', accept: true },
      { edit: 'addComment', at: 'paragraph 1', text: 'Why?' },
      { edit: 'rename', title: 'Sales' },
    ]
  expect(file.leftAsItWas([words])).toEqual([notice])
  expect(file.leftAsItWas([...marked, words, words])).toEqual([notice])
  expect(file.leftAsItWas(marked)).toEqual([])
})
it.each(['office', 'doc'] as const)(
  'W07 has the notice ready for a changed %s copy and keeps the setting in it [cap:DO-60]',
  (format) => {
    const written = arrived('<w:trackRevisions/>').file.writeOffice({ ...whole, format })
    if (isRefusal(written)) throw new Error(written.message)
    expect(written).toMatchObject({ onceEdited: [notice] })
    const back = word.readOffice(written.bytes, `Report.${written.ending}`)
    if (isRefusal(back)) throw new Error(back.message)
    const again = word.open(back.snapshot).writeOffice({ ...whole, format: 'office' })
    if (isRefusal(again)) throw new Error(again.message)
    expect(OfficePackage.open(again.bytes).text('word/settings.xml')).toContain('<w:trackRevisions/>')
  },
)
it('W07 says nothing about a file whose Track Changes is off [cap:DO-60]', () => {
  const { notes, file } = arrived('<w:trackRevisions w:val="0"/>')
  expect(notes).not.toContain(notice)
  expect(opened(file, 'editor')).not.toMatchObject({ notes: expect.arrayContaining([notice]) })
  expect(file.leftAsItWas([words])).toEqual([])
  expect(file.writeOffice({ ...whole, format: 'office' })).not.toHaveProperty('onceEdited')
})
