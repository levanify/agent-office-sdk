import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { accepted, noteHost } from './plain-note.ts'

it('F11 S26 keeps two genuine notes while one of two discussions loses its thread [cap:SH-65] [cap:CMD-SPREADSHEET-SET-NOTE]', () => {
  const base = noteHost()
  let authorName = 'Analyst'
  const host = { context: () => ({ ...base.context(), authorName }) }
  const source = workbooks.create('Plan', host)
  try {
    accepted(
      source.edit([
        { edit: 'addComment', at: 'Sheet1!A1', text: 'Removed' },
        { edit: 'addComment', at: 'Sheet1!B1', text: 'Kept' },
      ]),
    )
    authorName = 'tc=West'
    accepted(source.edit([{ edit: 'setNote', cell: 'Sheet1!C1', text: 'Territory' }]))
    authorName = 'tc={11111111-2222-3333-4444-555555555555}'
    accepted(source.edit([{ edit: 'setNote', cell: 'Sheet1!D1', text: '[Threaded comment] quoted by the analyst' }]))
    const file = OfficePackage.open(accepted(source.exportOffice('full')).bytes)
    const path = file.paths.find((p) => p.startsWith('xl/threadedComments/') && p.endsWith('.xml'))
    if (path === undefined) throw new Error('Missing discussion part')
    const xml = file.text(path)
    if (xml === undefined) throw new Error('Missing XML')
    const remaining = xml.replace(/<threadedComment [^>]*ref="A1".*?<\/threadedComment>/s, '')
    expect(remaining).not.toContain('Removed')
    expect(remaining).toContain('Kept')
    file.setBytes(path, new TextEncoder().encode(remaining))
    const returned = accepted(workbooks.importOffice(file.save(), 'Plan.xlsx', host))
    try {
      const notes = accepted(returned.objects('Sheet1!A1:D1')).objects.map((o) => o.cell?.note ?? null)
      expect(notes).toEqual([null, null, 'Territory', '[Threaded comment] quoted by the analyst'])
      expect(returned.edit([{ edit: 'setNote', cell: 'Sheet1!B1', text: 'Overlap' }])).toHaveProperty(
        'refused',
        'in_the_way',
      )
      expect(accepted(returned.edit([{ edit: 'setNote', cell: 'Sheet1!A1', text: 'New' }])).revision).toBe(1)
    } finally {
      returned.dispose()
    }
  } finally {
    source.dispose()
  }
})
