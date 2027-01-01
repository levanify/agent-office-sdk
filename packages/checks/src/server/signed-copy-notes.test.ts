import { Schema } from 'effect'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { bytesOfText, isSigned, OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { bytesAt, sends, sharesWith } from '../access/marked-files.ts'
import { changedFile } from '../decks/try-deck.ts'
import { exchangedDocument } from '../documents/exchanged-document.ts'
import { signedFile } from '../documents/signed-file.ts'
import { openFiles, type Files } from './changed-in-office.ts'
import { whomOf, good, idIn, joins, listIn, type Caller } from './test-office.ts'

const signedStill = 'The file is digitally signed, but this copy is not',
  ended = 'The digital signature that this file came with has ended. This copy is not signed'
let files: Files, viewer: Caller
beforeAll(async () => {
  files = await openFiles()
  viewer = await joins(files.office, files.acme, 'una')
}, 90_000)
afterAll(async () => {
  await files.close()
})
async function shared(type: 'document' | 'spreadsheet', name: string, bytes: Uint8Array): Promise<string> {
  const { boss, acme } = files,
    from = await sends(boss, name, bytes),
    id = idIn(await boss.do('create', { type, title: 'Signed', asNew: true, from }))
  await sharesWith(boss, id, whomOf(acme, 'una'), 'viewer')
  return id
}
async function notesFor(who: Caller, asked: Readonly<Record<string, unknown>>): Promise<readonly string[]> {
  const copy = await who.do('download', { format: 'office', ...asked })
  expect(isSigned(await bytesAt(copy))).toBe(false)
  return listIn(copy, 'notes', Schema.String)
}
async function endsSignature(id: string, edit: Readonly<Record<string, unknown>>): Promise<void> {
  const { boss } = files
  good(await boss.approve(good(await boss.tryEdit(id, [edit]))))
}

function workbookWithPivot(): Uint8Array {
  const context = shelfContext(),
    book = workbooks.create('Sales', { context: () => context })
  try {
    const made = book.edit([
      { edit: 'addSheet', name: 'Report' },
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Team', 'Quarter', 'Sales'],
          ['North', 'Q1', 8],
          ['South', 'Q1', 5],
        ],
      },
      {
        edit: 'setPivot',
        at: 'Report!A3',
        source: 'Sheet1!A1:C3',
        rows: 'Team',
        columns: 'Quarter',
        values: 'Sales',
      },
    ])
    if (isRefusal(made)) throw new Error(made.message)
    const left = book.exportOffice('full')
    if (isRefusal(left)) throw new Error(left.message)
    return left.bytes
  } finally {
    book.dispose()
  }
}
const report = { edit: 'setPivot', source: 'Sheet1!A1:C3', rows: 'Team', columns: 'Quarter', values: 'Sales' },
  pivotAt = (at: string): string =>
    `This copy holds plain values instead of the pivot at ${at}. They cannot be refreshed.`
it('F10 S11 names what a copy of a signed workbook lost beside its signature [cap:SH-49]', async () => {
  const { boss } = files,
    id = await shared('spreadsheet', 'Sales.xlsx', signedFile(workbookWithPivot())),
    copies = [
      [viewer, { id }],
      [boss, { id, numbersOnly: true }],
    ] as const
  for (const [who, asked] of copies) {
    const notes = await notesFor(who, asked)
    expect(notes[0]).toBe(signedStill)
    expect(notes).toContain('Unrecognized workbook part 1 was omitted from this copy.')
  }
  await endsSignature(id, { ...report, at: 'Report!H3' })
  for (const [who, asked] of copies) {
    const notes = await notesFor(who, asked)
    expect(notes[0]).toBe(ended)
    expect(notes).toContain(pivotAt('Report!H3'))
  }
}, 90_000)
it('F10 names the unknown page numbers in a copy of a signed document beside its signature [cap:DO-66]', async () => {
  const { boss } = files,
    pages = 'Page numbers show ? until Word updates the fields, because this copy was made without a page layout',
    field =
      '<w:p><w:r><w:t>See page </w:t></w:r><w:fldSimple w:instr=" PAGEREF nowhere "><w:r><w:t>?</w:t></w:r></w:fldSimple></w:p>',
    bytes = changedFile(exchangedDocument(), (path, text) =>
      path === 'word/document.xml' ? text.replace('<w:body>', `<w:body>${field}`) : text,
    ),
    id = await shared('document', 'Signed.docx', signedFile(bytes))
  const first = await notesFor(viewer, { id })
  expect(first[0]).toBe(signedStill)
  expect(first).toContain(pages)
  await endsSignature(id, { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Later' }] })
  for (const who of [viewer, boss]) {
    const notes = await notesFor(who, { id })
    expect(notes[0]).toBe(ended)
    expect(notes).toContain(pages)
  }
}, 90_000)
it('F10 names what a copy of a signed workbook lost in at most ten notes [cap:SH-49]', async () => {
  const pack = OfficePackage.open(workbookWithPivot()),
    main = 'xl/workbook.xml',
    parts = Array.from({ length: 9 }, (_, n) => `xl/vendor/ledger${n}.bin`)
  for (const path of parts) pack.setBytes(path, bytesOfText(path), 'application/octet-stream')
  pack.setRelations(main, [
    ...pack.relations(main),
    ...parts.map((target, n) => ({
      id: `rIdVendor${n}`,
      type: 'https://example.com/ledger',
      target,
      external: false,
    })),
  ])
  const id = await shared('spreadsheet', 'Vendor.xlsx', signedFile(pack.save()))
  await endsSignature(id, { ...report, at: 'Report!H3' })
  await files.boss.tryEdit(id, [{ edit: 'setCells', at: 'Sheet1!C2', values: [[80]] }])
  const notes = await notesFor(viewer, { id })
  expect(notes).toHaveLength(10)
  expect(notes[0]).toBe(ended)
  expect(notes[1]).toBe(pivotAt('Report!H3'))
  expect(notes[2]).toContain('was not up to date')
  expect(notes[9]).toBe('And 2 more notes')
}, 90_000)
