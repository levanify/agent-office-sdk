import { isRefusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { binaryFixture } from './binary-fixture.ts'
function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'row' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function varied(mode: 'wide' | 'trailing' | 'zero' | 'repeated') {
  const parts = OfficePackage.open(binaryFixture())
  const path = 'grid/book.bin'
  const data = Buffer.from(parts.bytes(path) ?? [])
  const at = data.indexOf(Buffer.from([0x9c, 1]))
  if (at < 0) throw Error('Missing tab declaration')
  const tab = at + 3,
    end = tab + (data[at + 2] ?? 0)
  let bytes = data
  if (mode === 'wide' || mode === 'trailing') {
    const split = mode === 'wide' ? tab + 4 : end
    data[at + 2] = end - tab + 4
    bytes = Buffer.concat([data.subarray(0, split), Buffer.alloc(4), data.subarray(split)])
  } else if (mode === 'zero') data.writeUInt32LE(0, tab + 4)
  else {
    const link = parts.relate(
      path,
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
      'grid/second.bin',
    )
    parts.setBytes(
      'grid/second.bin',
      parts.bytes('grid/data.bin') ?? new Uint8Array(),
      'application/vnd.ms-excel.worksheet',
    )
    const second = Buffer.from(data.subarray(at, end))
    second.write(link, 15, 'utf16le')
    second.write('Next', second.length - 8, 'utf16le')
    bytes = Buffer.concat([data.subarray(0, end), second, data.subarray(end)])
  }
  parts.setBytes(path, bytes)
  return workbooks.importOffice(parts.save(), 'Fixture.xlsb', host())
}
it('F01 reads a BIFF12 tab with a reserved zero before its identifier and binds the related sheet [cap:SH-78]', () => {
  const book = varied('wide')
  expect(book).not.toHaveProperty('refused')
  if (isRefusal(book)) throw Error(book.message)
  try {
    const range = book.range('Plan!A1')
    if (isRefusal(range)) throw Error(range.message)
    const result = range.read()
    if (isRefusal(result)) throw Error(result.message)
    expect(result.cells[0]?.[0]?.value).toBe(3.5)
  } finally {
    book.dispose()
  }
})
it('F03 rejects BIFF12 tabs with trailing bytes, missing or duplicated identities [cap:SH-78]', () => {
  for (const mode of ['trailing', 'zero', 'repeated'] as const) {
    const book = varied(mode)
    if (!isRefusal(book)) book.dispose()
    expect(book).toHaveProperty('refused', 'invalid')
  }
})
