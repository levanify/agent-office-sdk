import { createHash } from 'node:crypto'
import { isRefusal, type Refusal } from '@office/core'
import { unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function author() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-23T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const exported = (book: Book) => done(book.exportOffice()).bytes
const reopened = (book: Book) => done(workbooks.importOffice(exported(book), 'Operations.xlsx', author()))
const protection = (book: Book): string =>
  /<sheetProtection[^>]*>/.exec(
    new TextDecoder().decode(unpackFiles(exported(book)).get('xl/worksheets/sheet1.xml')),
  )?.[0] ?? ''
const said = (xml: string, name: string): string => new RegExp(' ' + name + '="([^"]*)"').exec(xml)?.[1] ?? ''
function opensInExcel(xml: string, password: string): boolean {
  let hash = createHash('sha512')
    .update(Buffer.from(said(xml, 'saltValue'), 'base64'))
    .update(Buffer.from(password, 'utf16le'))
    .digest()
  for (let turn = 0; turn < Number(said(xml, 'spinCount')); turn++) {
    const count = Buffer.alloc(4)
    count.writeUInt32LE(turn)
    hash = createHash('sha512').update(hash).update(count).digest()
  }
  return said(xml, 'algorithmName') === 'SHA-512' && hash.toString('base64') === said(xml, 'hashValue')
}
const protect = { edit: 'protectSheet', sheet: 'Sheet1', on: true } as const
const release = { edit: 'protectSheet', sheet: 'Sheet1', on: false } as const
function locked(password: string): Book {
  const book = workbooks.create('Operations', author())
  done(book.edit([{ ...protect, password }]))
  return book
}

it('S18 writes the sheet password into the Excel file, and only that password opens it again', () => {
  const book = locked('harbour'),
    xml = protection(book)
  expect([opensInExcel(xml, 'harbour'), opensInExcel(xml, 'Harbour')]).toEqual([true, false])
  const again = reopened(book)
  expect(again.edit([release])).toHaveProperty('refused', 'wrong_password')
  expect(again.edit([{ ...release, password: 'Harbour' }])).toHaveProperty('refused', 'wrong_password')
  done(again.edit([{ ...release, password: 'harbour' }]))
  expect(protection(again)).toBe('')
})

it('S18 replaces or drops the password of an opened Excel file instead of bringing the old one back', () => {
  const replaced = reopened(locked('harbour'))
  done(replaced.edit([{ ...release, password: 'harbour' }]))
  done(replaced.edit([{ ...protect, password: 'lantern' }]))
  const xml = protection(replaced)
  expect([opensInExcel(xml, 'lantern'), opensInExcel(xml, 'harbour')]).toEqual([true, false])
  const dropped = reopened(locked('harbour'))
  done(dropped.edit([{ ...release, password: 'harbour' }]))
  done(dropped.edit([protect]))
  expect(protection(dropped)).toContain('sheet="1"')
  expect(said(protection(dropped), 'hashValue')).toBe('')
  done(reopened(dropped).edit([release]))
})
