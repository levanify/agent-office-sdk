import { availableParallelism, loadavg } from 'node:os'
import { deflateRawSync } from 'node:zlib'
import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import { isRefusal, type Refusal } from '@office/core'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { fileWorkers, type Reply } from '@office/server'
import { documentWith } from '../documents/tracked-document.ts'
import { company, idIn, type Company } from '../server/test-office.ts'
import { bytesAt, sends } from './marked-files.ts'
import { fontFolder, realOffice, type RealOffice } from './office-with-real-files.ts'

const million = 1024 * 1024, types = { xlsx: 'spreadsheet', pptx: 'deck', docx: 'document', csv: 'spreadsheet', tsv: 'spreadsheet' } as const
type Ending = keyof typeof types
interface Packed { readonly name: string; readonly bytes: Uint8Array; readonly says?: number; readonly inside: number }
const packed = (name: string, text: string | Uint8Array): Packed => ({ name, bytes: deflateRawSync(text, { level: 9 }), inside: text.length })
const spaces = (megabytes: number): Uint8Array => new Uint8Array(megabytes * million).fill(0x20)
function zipOf(files: readonly Packed[], sharesOneBody = false): Uint8Array {
  const locals: Buffer[] = [], list: Buffer[] = []
  let at = 0, shared = -1
  for (const { name, bytes, says, inside } of files) {
    const title = Buffer.from(name), size = says ?? inside, head = Buffer.alloc(30), entry = Buffer.alloc(46)
    const from = sharesOneBody && shared >= 0 && name.startsWith('xl/more') ? shared : at
    head.writeUInt32LE(0x04034b50, 0); head.writeUInt16LE(20, 4); head.writeUInt16LE(8, 8); head.writeUInt32LE(bytes.length, 18); head.writeUInt32LE(size, 22); head.writeUInt16LE(title.length, 26)
    entry.writeUInt32LE(0x02014b50, 0); entry.writeUInt16LE(20, 4); entry.writeUInt16LE(20, 6); entry.writeUInt16LE(8, 10); entry.writeUInt32LE(bytes.length, 20); entry.writeUInt32LE(size, 24); entry.writeUInt16LE(title.length, 28); entry.writeUInt32LE(from, 42)
    list.push(entry, title)
    if (from !== at) continue
    if (name.startsWith('xl/more')) shared = at
    locals.push(head, title, Buffer.from(bytes)); at += 30 + title.length + bytes.length
  }
  const listed = Buffer.concat(list), end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(files.length, 8); end.writeUInt16LE(files.length, 10); end.writeUInt32LE(listed.length, 12); end.writeUInt32LE(at, 16)
  return Buffer.concat([...locals, listed, end])
}
const asksForMore = (text: string): string => text.replace(/(?<=<\?xml[^>]*\?>)/, '<!DOCTYPE x [<!ENTITY a "aaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;"><!ENTITY c SYSTEM "file:///etc/hosts">]>')

describe('files made to break something', () => {
  const told: unknown[] = []
  let its: RealOffice, acme: Company, good: Readonly<Record<'xlsx' | 'pptx' | 'docx', Uint8Array>>
  beforeAll(async () => {
    its = await realOffice({ workshop: fileWorkers(fontFolder, (error) => { told.push(error) }, { secondsToStart: 300 }) }); acme = await company(its.office, 'acme')
    const { boss } = acme, book = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Book' })), deck = idIn(await boss.do('create', { type: 'deck', title: 'Deck' }))
    await boss.edit(book, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['One', 1]] }]); await boss.edit(deck, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'One' }])
    const office = async (id: string): Promise<Uint8Array> => bytesAt(await boss.do('download', { id, format: 'office' }))
    good = { xlsx: await office(book), pptx: await office(deck), docx: documentWith('<w:p><w:r><w:t>One</w:t></w:r></w:p>') }
  }, 900_000)
  beforeEach(() => { its.clock.passes(61_000) })
  afterAll(async () => { await its.close() })
  const arrives = async (ending: Ending, bytes: Uint8Array): Promise<Reply | Refusal> => acme.boss.send('create', { type: types[ending], title: 'Odd', asNew: true, from: await sends(acme.boss, `odd.${ending}`, bytes), changeId: acme.boss.changeId() })
  const partsOf = (bytes: Uint8Array): readonly Packed[] => { const pack = OfficePackage.open(bytes); return pack.paths.map((p) => packed(p, pack.bytes(p) ?? '')) }
  const mainIn = (ending: 'xlsx' | 'pptx' | 'docx'): string => OfficePackage.open(good[ending]).paths.find((p) => /^(xl\/worksheets|ppt\/slides|word)\/(sheet1|slide[^/]*|document)\.xml$/.test(p)) ?? ''
  const bombs: readonly (readonly [string, (parts: readonly Packed[], path: string) => Uint8Array])[] = [
    ['one part of 1.4 GB', (parts, path) => zipOf(parts.map((p) => (p.name === path ? packed(path, spaces(1_400)) : p)))],
    ['one part of 1.4 GB that says it has ten bytes', (parts, path) => zipOf(parts.map((p) => (p.name === path ? { ...packed(path, spaces(1_400)), says: 10 } : p)))],
    ['a part that says it has 4 GB', (parts, path) => zipOf(parts.map((p) => (p.name === path ? { ...p, says: 0xfffffff0 } : p)))],
    ['2,000 parts of 4 MB that are one and the same', (parts) => { const one = packed('', spaces(4)); return zipOf([...parts, ...Array.from({ length: 2_000 }, (_, n) => ({ ...one, name: `xl/more${n}.xml`, says: 4 * million }))], true) }],
    ['60,000 empty parts', (parts) => zipOf([...parts, ...Array.from({ length: 60_000 }, (_, n) => packed(`xl/empty${n}.xml`, ''))])],
  ]
  it.each(bombs)('V11 refuses a file with %s, while everybody else goes on working', async (_name, make) => {
    for (const ending of ['xlsx', 'pptx', 'docx'] as const) {
      const from = performance.now(), answer = await arrives(ending, make(partsOf(good[ending]), mainIn(ending))), took = performance.now() - from
      expect([ending, isRefusal(answer) ? answer.refused : 'taken']).toEqual([ending, expect.stringMatching(/^(invalid|too_large)$/)])
      expect(took).toBeLessThan(60_000 * Math.max(1, (loadavg()[0] ?? 0) / availableParallelism()))
    }
    expect([...its.noted, ...told]).toEqual([])
  }, 900_000)
  it('V11 reads nothing that a file asks for from this computer, and refuses words that stand for other words', async () => {
    for (const ending of ['xlsx', 'pptx', 'docx'] as const) for (const path of [mainIn(ending), '[Content_Types].xml', '_rels/.rels']) {
      const pack = OfficePackage.open(good[ending]), answer = await arrives(ending, zipOf(partsOf(good[ending]).map((p) => (p.name === path ? packed(path, asksForMore(textOfBytes(pack.bytes(path) ?? bytesOfText('')))) : p))))
      expect([ending, path, isRefusal(answer) ? answer.refused : 'taken']).toEqual([ending, path, 'invalid'])
    }
    expect([...its.noted, ...told]).toEqual([])
  }, 900_000)
  it('V11 gives no file that leads out of its own folder to the next reader', async () => {
    for (const ending of ['xlsx', 'pptx', 'docx'] as const) {
      const made = await arrives(ending, zipOf([...partsOf(good[ending]), packed('../../evil.sh', 'x'), packed('/etc/evil', 'x'), packed('..\\evil.bat', 'x'), packed('__proto__', 'x')]))
      if (isRefusal(made)) { expect(made.refused).toBe('invalid'); continue }
      const back = OfficePackage.open(await bytesAt(await acme.boss.do('download', { id: idIn(made), format: 'office' })))
      expect(back.paths.filter((p) => p.startsWith('/') || p.includes('\\') || p.includes('..') || p.includes('__proto__'))).toEqual([])
    }
  }, 900_000)
  it('V11 answers about a sheet with one filled cell in its last corner at once', async () => {
    const id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Wide' })), from = performance.now()
    await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['First']] }, { edit: 'setCells', at: 'Sheet1!XFD1048576', values: [['Last']] }])
    const wrong: unknown[] = []
    for (const [name, input] of [['fetch', { what: 'content' }], ['fetch', { what: 'outline' }], ['fetch', { what: 'content', place: 'Sheet1!A1:XFD1048576' }], ['fetch', { what: 'picture', place: 'Sheet1' }], ['fetch', { what: 'trace', place: 'Sheet1!A1:XFD1048576' }], ['download', { format: 'csv', place: 'Sheet1' }], ['download', { format: 'office' }], ['download', { format: 'pdf' }]] as const) {
      const start = performance.now(), answer = await acme.boss.send(name, { id, ...input }), took = Math.round(performance.now() - start)
      if (took > 5_000 || (isRefusal(answer) && !['too_large', 'invalid', 'unsupported'].includes(answer.refused))) wrong.push([name, input, took, answer])
    }
    expect(wrong).toEqual([])
    expect(performance.now() - from).toBeLessThan(30_000)
    expect([...its.noted, ...told]).toEqual([])
  }, 900_000)
  it('V11 writes a text that looks like a formula into a CSV so that no program runs it', async () => {
    const id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Texts' })), texts = ['=cmd|\' /C calc\'!A0', '+1+1', '-2+3', '@SUM(1)', '\t=1', '\r=1', '\n=1', ' =1', '＝1', '"=1', ';=1', 'x,=1']
    await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: texts.map((text) => [{ kind: 'text', text }]) }])
    const csv = textOfBytes(await bytesAt(await acme.boss.do('download', { id, format: 'csv', place: 'Sheet1' })))
    const fields = (csv.replace('\uFEFF', '').match(/"(?:[^"]|"")*"|[^,\r\n]+/g) ?? []).map((field) => (field.startsWith('"') ? field.slice(1, -1).replaceAll('""', '"') : field))
    expect(fields).toHaveLength(texts.length)
    expect(fields.filter((field) => /^[=+@\-\t\r\n＝]/.test(field))).toEqual([])
  })
})
