import { isRefusal, type Refusal } from '@office/core'
import { passwordEncryption, workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { compoundParts, flatCompound } from './compound-bytes.ts'
import { lockedParts, lockedStandard, unlockedFile } from './office-lock.ts'

const host = () => {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-23T09:00:00.000Z',
      author: 'local',
      ids: { next: () => `place${++next}` },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function success<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const why = (value: unknown) => (isRefusal(value) ? value.refused : 'opened')
const secret = 'Zürich 東京 7!'
interface Asked {
  readonly key: string
  readonly name: string
  readonly purpose: 'open' | 'save'
}
const report = { name: 'Report.xlsx', key: 'vault/report' }
const keeper = (password: string | undefined, ask: (request: Asked) => void = () => undefined, file = report) => {
  expect('openProtected' in workbooks).toBe(true)
  const provider = passwordEncryption({
    crypto: globalThis.crypto,
    password: ({ name, key, purpose }) => {
      ask({ name, key, purpose })
      return Promise.resolve(key === report.key ? password : undefined)
    },
  })
  return { ...file, provider }
}
function budget(rows = 2) {
  const session = workbooks.create('Report', host())
  success(
    session.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [[5, 7, '=A1*B1']] },
      {
        edit: 'setCells',
        at: 'Sheet1!A2',
        values: Array.from({ length: rows }, (_, i) => [i, `Line ${(i * 7919) % 10007}`]),
      },
    ]),
  )
  return session
}
const plain = (rows?: number) => success(budget(rows).exportOffice()).bytes
const cell = (session: ReturnType<typeof workbooks.create>) =>
  success(success(session.range('Sheet1!C1')).read()).cells[0]?.[0]
const contents = (session: ReturnType<typeof workbooks.create>) =>
  success(success(session.range('Sheet1!A1:C9')).read()).cells

it('F04 opens AES workbooks from an independent writer and never keeps the password in the workbook [cap:SH-72]', async () => {
  const asked: Asked[] = [],
    keys = keeper(secret, (request) => asked.push(request)),
    whole = [
      lockedParts(plain(), secret),
      lockedParts(plain(9000), secret, { hash: 'SHA1', bits: 128, turns: 50 }),
      lockedParts(plain(), secret, { hash: 'SHA384', bits: 192, turns: 0 }),
      lockedStandard(plain(), secret),
    ].map(flatCompound),
    files = [...whole, ...whole.slice(0, 1).map((file) => file.slice(0, -16))]
  for (const file of files) {
    const before = file.slice(),
      opened = success(await workbooks.openProtected(file, host(), keys))
    expect(cell(opened)?.value).toBe(35)
    expect(Buffer.from(before).equals(file)).toBe(true)
    success(success(opened.range('Sheet1!A1')).set([[6]]))
    expect(cell(opened)?.value).toBe(42)
    expect(Buffer.from(success(opened.save())).includes(Buffer.from('Zürich'))).toBe(false)
    for (const copy of [
      opened.exportOffice(),
      opened.exportOds(),
      opened.exportXls(),
      opened.exportXlsb(),
      opened.exportDelimited('csv'),
    ])
      expect(why(copy)).toBe('not_allowed')
  }
  expect(asked).toEqual(files.map(() => ({ ...report, purpose: 'open' })))
}, 60_000)
it('F04 saves an encrypted copy that an independent reader opens with fresh keys each time [cap:SH-72]', async () => {
  const session = budget(9000),
    asked: Asked[] = [],
    keys = keeper(secret, (request) => asked.push(request)),
    first = success(await session.exportProtected(keys)),
    second = success(await session.exportProtected(keys)),
    partsOf = (bytes: Uint8Array) => new Map(compoundParts(bytes).map((part) => [part.path, part.bytes])),
    one = partsOf(first.bytes),
    two = partsOf(second.bytes)
  expect(first.ending).toBe('xlsx')
  expect([...one.keys()].sort()).toEqual([
    '\u0006DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace',
    '\u0006DataSpaces/DataSpaceMap',
    '\u0006DataSpaces/TransformInfo/StrongEncryptionTransform/\u0006Primary',
    '\u0006DataSpaces/Version',
    'EncryptedPackage',
    'EncryptionInfo',
  ])
  expect(Buffer.from(one.get('EncryptionInfo') ?? []).toString()).toContain('spinCount="100000"')
  for (const name of ['EncryptedPackage', 'EncryptionInfo'])
    expect(Buffer.from(one.get(name) ?? []).equals(two.get(name) ?? new Uint8Array())).toBe(false)
  const inside = unlockedFile(one, secret)
  expect(cell(success(workbooks.importOffice(inside, report.name, host())))?.value).toBe(35)
  expect(() => unlockedFile(one, 'Zürich')).toThrow()
  expect(asked.map(({ purpose }) => purpose)).toEqual(['save', 'save'])
  expect(session.revision).toBe(1)
}, 60_000)
it('F04 reopens its own encrypted copy after an edit and keeps the copy choice, history and calculations [cap:SH-72]', async () => {
  const keys = keeper(secret),
    file = success(await budget().exportProtected(keys)),
    opened = success(await workbooks.openProtected(file.bytes, host(), keys))
  success(success(opened.range('Sheet1!A1')).set([[8]]))
  const numbers = success(await opened.exportProtected(keys, 'numbers')),
    again = success(await workbooks.openProtected(numbers.bytes, host(), keys))
  expect(cell(opened)).toMatchObject({ value: 56, formula: '=A1*B1' })
  expect(cell(again)).toMatchObject({ value: 56 })
  expect(cell(again)?.formula).toBeUndefined()
  success(opened.undo())
  expect(cell(opened)?.value).toBe(35)
}, 60_000)
it('F04 refuses a wrong password, a declining host and a changed file without touching the source [cap:SH-72]', async () => {
  const good = lockedParts(plain(9000), secret),
    changed = (name: string, change: (bytes: Buffer) => Uint8Array) =>
      flatCompound(
        new Map([...good].map(([path, bytes]) => [path, path === name ? change(Buffer.from(bytes)) : bytes])),
      ),
    written = (at: number, value: number) =>
      changed('EncryptedPackage', (bytes) => {
        bytes.writeUInt32LE(value, at)
        return bytes
      }),
    text = (from: RegExp, to: string) =>
      changed('EncryptionInfo', (bytes) =>
        Buffer.concat([bytes.subarray(0, 8), Buffer.from(bytes.toString('utf8', 8).replace(from, to))]),
      ),
    file = flatCompound(good),
    loop = Buffer.from(file)
  loop.writeUInt32LE(0, (loop.readUInt32LE(76) + 1) * 512)
  const cases: readonly (readonly [string, Uint8Array, string | undefined, string])[] = [
    ['a wrong password', file, 'other', 'wrong_password'],
    ['a different letter case', file, secret.toLowerCase(), 'wrong_password'],
    ['no password from the host', file, undefined, 'not_allowed'],
    ['an empty password from the host', file, '', 'not_allowed'],
    ['a changed byte', written(4000, 1), secret, 'invalid'],
    ['a changed length', written(0, 9), secret, 'invalid'],
    ['an impossible length', written(4, 9), secret, 'invalid'],
    ['a missing integrity code', text(/<dataIntegrity[^>]*>/, ''), secret, 'invalid'],
    ['a changed integrity code', text(/encryptedHmacValue="..../, 'encryptedHmacValue="AAAA'), secret, 'invalid'],
    ['too much work', text(/spinCount="\d+"/, 'spinCount="4000000000"'), secret, 'unsupported'],
    ['an unknown cipher', text(/cipherAlgorithm="AES"/g, 'cipherAlgorithm="RC2"'), secret, 'unsupported'],
    ['a certificate', text(/keyEncryptor uri="[^"]*"/, 'keyEncryptor uri="urn:certificate"'), secret, 'unsupported'],
    ['a shortened file', file.slice(0, 4096), secret, 'invalid'],
    ['a sector loop', loop, secret, 'invalid'],
    ['an ordinary workbook', plain(), secret, 'invalid'],
  ]
  for (const [says, bytes, password, expected] of cases) {
    const before = Buffer.from(bytes),
      answer = await workbooks.openProtected(bytes, host(), keeper(password))
    expect(why(answer), says).toBe(expected)
    expect(before.equals(bytes), says).toBe(true)
    if (isRefusal(answer)) expect(answer.message).not.toContain(secret)
  }
  expect(why(workbooks.importOffice(file, report.name, host()))).toBe('invalid')
}, 60_000)
it('F04 refuses an encrypted save without a usable password or name and leaves the session unchanged [cap:SH-72]', async () => {
  const session = budget(),
    before = contents(session)
  for (const [says, target, password, expected] of [
    ['no password', report, undefined, 'not_allowed'],
    ['an empty password', report, '', 'not_allowed'],
    ['another key', { ...report, key: 'vault/other' }, secret, 'not_allowed'],
    ['a password that Excel cannot take', report, 'x'.repeat(256), 'invalid'],
    ['a text file', { ...report, name: 'Report.csv' }, secret, 'invalid'],
  ] as const)
    expect(why(await session.exportProtected(keeper(password, undefined, target))), says).toBe(expected)
  expect(contents(session)).toEqual(before)
  expect(session.revision).toBe(1)
  success(session.undo())
  success(session.redo())
  expect(contents(session)).toEqual(before)
  session.dispose()
  expect(why(await session.exportProtected(keeper(secret)))).toBe('deleted')
}, 60_000)
