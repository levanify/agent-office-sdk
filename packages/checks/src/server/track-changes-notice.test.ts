import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { OfficePackage } from '@office/ooxml'
import type { Reply } from '@office/server'
import { given, inOffice, openFiles, sendBack, type Files } from './changed-in-office.ts'
import { good, idIn } from './test-office.ts'

const notice = 'Track Changes is on in this file, but changes made here are saved without marks'
const settings = 'word/settings.xml'
const switched = (bytes: Uint8Array, to: string): Uint8Array =>
  inOffice(bytes, (text, path) => (path === settings ? text.replace(/<w:zoom[^>]*>/, `$&${to}`) : text))
const notesOf = (reply: Reply): readonly unknown[] => (Array.isArray(reply['notes']) ? reply['notes'] : [])
const words = (text: string) => ({ edit: 'setText', at: 'paragraph 1', text })

describe('a Word file with Track Changes on', () => {
  let files: Files, plain: Uint8Array
  const arrives = async (to: string): Promise<Reply> =>
    good(await sendBack(files.boss, 'docx', switched(plain, to), { in: files.acme.shared, asNew: true }))
  beforeAll(async () => {
    files = await openFiles()
    const made = idIn(await files.boss.do('create', { type: 'document', title: 'Made', in: files.acme.shared }))
    await files.boss.edit(made, [words('Four units sold')])
    plain = await given(files.boss, made)
  }, 300_000)
  afterAll(async () => {
    await files.close()
  })

  it('W07 says on arrival, on every opening and after every edit that changes here carry no marks [cap:DO-60]', async () => {
    const arrived = await arrives('<w:trackRevisions/>'),
      id = idIn(arrived)
    expect(notesOf(arrived)).toContain(notice)
    expect(notesOf(await files.boss.read(id, { what: 'outline' }))).toContain(notice)
    expect(notesOf(await files.boss.edit(id, [words('Five units sold')]))).toEqual([notice])
    expect(notesOf(await files.boss.edit(id, [words('Six units sold')]))).toEqual([notice])
    expect(notesOf(await files.boss.read(id, { what: 'outline' }))).toContain(notice)
  }, 170_000)
  it('W07 leaves the notice out after an edit that marks its change, a decision and a comment [cap:DO-60]', async () => {
    const id = idIn(await arrives('<w:trackRevisions/>'))
    expect(notesOf(await files.boss.edit(id, [{ ...words('Five'), part: { find: 'Four' }, tracked: true }]))).toEqual(
      [],
    )
    expect(notesOf(await files.boss.edit(id, [{ edit: 'reviewChanges', changes: 'all', accept: true }]))).toEqual([])
    expect(notesOf(await files.boss.edit(id, [{ edit: 'addComment', at: 'paragraph 1', text: 'Why?' }]))).toEqual([])
  }, 170_000)
  it.each(['office', 'doc'] as const)(
    'W07 says it with a changed %s download, not with an untouched one, and keeps the setting [cap:DO-60]',
    async (format) => {
      const { boss } = files,
        id = idIn(await arrives('<w:trackRevisions/>'))
      expect(notesOf(await boss.do('download', { id, format }))).not.toContain(notice)
      await boss.edit(id, [words('Five units sold')])
      expect(notesOf(await boss.do('download', { id, format }))).toContain(notice)
      expect(OfficePackage.open(await given(boss, id)).text(settings)).toContain('<w:trackRevisions/>')
    },
    170_000,
  )
  it('W07 says nothing about a file whose Track Changes is off [cap:DO-60]', async () => {
    const { boss } = files,
      arrived = await arrives('<w:trackRevisions w:val="0"/>'),
      id = idIn(arrived)
    expect(notesOf(arrived)).not.toContain(notice)
    expect(notesOf(await boss.read(id, { what: 'outline' }))).not.toContain(notice)
    expect(notesOf(await boss.edit(id, [words('Five units sold')]))).toEqual([])
    expect(notesOf(await boss.do('download', { id, format: 'office' }))).not.toContain(notice)
  }, 170_000)
})
