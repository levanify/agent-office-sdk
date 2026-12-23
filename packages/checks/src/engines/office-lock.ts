import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes, type BinaryLike } from 'node:crypto'

const label = (hex: string) => Buffer.from(hex, 'hex')
const marks = {
  input: label('fea7d2763b4b9e79'),
  value: label('d7aa0f6d3061344e'),
  key: label('146e0be7abacd0d6'),
  mac: label('5fb2ad010cb9e1f6'),
  code: label('a0677f02b22c8433'),
}
const whole = (n: number) => {
  const out = Buffer.alloc(4)
  out.writeUInt32LE(n)
  return out
}
const sized = (bytes: Buffer, size: number) => Buffer.concat([bytes, Buffer.alloc(size, 0x36)]).subarray(0, size)
const padded = (bytes: Buffer) => Buffer.concat([bytes, Buffer.alloc((16 - (bytes.length % 16)) % 16)])
const hash = (name: string, ...parts: readonly BinaryLike[]) =>
  parts.reduce((sum, part) => sum.update(part), createHash(name)).digest()
const aes = (key: Buffer) => `aes-${key.length * 8}-cbc`
function lock(key: Buffer, iv: Buffer, bytes: Buffer) {
  const work = createCipheriv(aes(key), key, iv).setAutoPadding(false)
  return Buffer.concat([work.update(padded(bytes)), work.final()])
}
function unlock(key: Buffer, iv: Buffer, bytes: Buffer) {
  const work = createDecipheriv(aes(key), key, iv).setAutoPadding(false)
  return Buffer.concat([work.update(bytes), work.final()])
}
function stretched(name: string, salt: Buffer, password: string, turns: number) {
  let sum = hash(name, salt, Buffer.from(password, 'utf16le'))
  for (let i = 0; i < turns; i++) sum = hash(name, whole(i), sum)
  return sum
}
const segments = (bytes: Buffer) =>
  Array.from({ length: Math.ceil(bytes.length / 4096) }, (_, i) => bytes.subarray(i * 4096, (i + 1) * 4096))

export interface LockChoice {
  readonly hash: 'SHA1' | 'SHA256' | 'SHA384' | 'SHA512'
  readonly bits: 128 | 192 | 256
  readonly turns: number
}
export function lockedParts(
  file: Uint8Array,
  password: string,
  choice: LockChoice = { hash: 'SHA512', bits: 256, turns: 1000 },
): ReadonlyMap<string, Uint8Array> {
  const size = choice.bits / 8,
    salt = randomBytes(16),
    dataSalt = randomBytes(16),
    key = randomBytes(size),
    long = hash(choice.hash).length,
    sum = stretched(choice.hash, salt, password, choice.turns),
    own = (mark: Buffer) => sized(hash(choice.hash, sum, mark), size),
    iv = (mark: Buffer) => sized(hash(choice.hash, dataSalt, mark), 16),
    input = randomBytes(16),
    macKey = randomBytes(long),
    length = Buffer.alloc(8)
  length.writeBigUInt64LE(BigInt(file.length))
  const packed = Buffer.concat([length, ...segments(Buffer.from(file)).map((part, i) => lock(key, iv(whole(i)), part))])
  const said = (bytes: Buffer) => bytes.toString('base64'),
    settings = `saltSize="16" blockSize="16" keyBits="${choice.bits}" hashSize="${long}" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="${choice.hash}"`,
    code = createHmac(choice.hash, macKey).update(packed).digest(),
    info =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><keyData ${settings} saltValue="${said(dataSalt)}"/>` +
      `<dataIntegrity encryptedHmacKey="${said(lock(key, iv(marks.mac), macKey))}" encryptedHmacValue="${said(lock(key, iv(marks.code), code))}"/>` +
      `<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="${choice.turns}" ${settings} saltValue="${said(salt)}" encryptedVerifierHashInput="${said(lock(own(marks.input), salt, input))}" encryptedVerifierHashValue="${said(lock(own(marks.value), salt, hash(choice.hash, input)))}" encryptedKeyValue="${said(lock(own(marks.key), salt, key))}"/></keyEncryptor></keyEncryptors></encryption>`
  return new Map<string, Uint8Array>([
    ['EncryptedPackage', packed],
    ['EncryptionInfo', Buffer.concat([label('0400040040000000'), Buffer.from(info)])],
  ])
}

export function unlockedFile(parts: ReadonlyMap<string, Uint8Array>, password: string): Uint8Array {
  const info = Buffer.from(parts.get('EncryptionInfo') ?? []),
    packed = Buffer.from(parts.get('EncryptedPackage') ?? []),
    [data = '', access = ''] = info.toString('utf8', 8).split('<keyEncryptors>'),
    said = (from: string, name: string) => new RegExp(` ${name}="([^"]*)"`).exec(from)?.[1] ?? '',
    raw = (from: string, name: string) => Buffer.from(said(from, name), 'base64'),
    name = said(access, 'hashAlgorithm'),
    size = Number(said(access, 'keyBits')) / 8,
    salt = raw(access, 'saltValue'),
    sum = stretched(name, salt, password, Number(said(access, 'spinCount'))),
    own = (mark: Buffer) => sized(hash(name, sum, mark), size),
    input = unlock(own(marks.input), salt, raw(access, 'encryptedVerifierHashInput')),
    check = unlock(own(marks.value), salt, raw(access, 'encryptedVerifierHashValue')),
    long = Number(said(access, 'hashSize'))
  if (!hash(name, input).equals(check.subarray(0, long))) throw new Error('The password is wrong')
  const key = unlock(own(marks.key), salt, raw(access, 'encryptedKeyValue')).subarray(0, size),
    dataName = said(data, 'hashAlgorithm'),
    dataSalt = raw(data, 'saltValue'),
    iv = (mark: Buffer) => sized(hash(dataName, dataSalt, mark), 16),
    macKey = unlock(key, iv(marks.mac), raw(data, 'encryptedHmacKey')).subarray(0, long),
    code = unlock(key, iv(marks.code), raw(data, 'encryptedHmacValue')).subarray(0, long)
  if (!createHmac(dataName, macKey).update(packed).digest().equals(code)) throw new Error('The file was changed')
  return Buffer.concat(segments(packed.subarray(8)).map((part, i) => unlock(key, iv(whole(i)), part))).subarray(
    0,
    Number(packed.readBigUInt64LE(0)),
  )
}

export function lockedStandard(file: Uint8Array, password: string): ReadonlyMap<string, Uint8Array> {
  const salt = randomBytes(16),
    sum = hash('sha1', stretched('sha1', salt, password, 50_000), whole(0)),
    half = Buffer.alloc(64, 0x36)
  for (const [i, byte] of sum.entries()) half[i] = 0x36 ^ byte
  const key = hash('sha1', half).subarray(0, 16),
    simple = (bytes: Buffer) => {
      const work = createCipheriv('aes-128-ecb', key, null).setAutoPadding(false)
      return Buffer.concat([work.update(padded(bytes)), work.final()])
    },
    input = randomBytes(16),
    provider = Buffer.from('Microsoft Enhanced RSA and AES Cryptographic Provider\0', 'utf16le'),
    header = Buffer.concat([...[0x24, 0, 0x660e, 0x8004, 128, 0x18, 0, 0].map(whole), provider]),
    length = Buffer.alloc(8)
  length.writeBigUInt64LE(BigInt(file.length))
  return new Map<string, Uint8Array>([
    ['EncryptedPackage', Buffer.concat([length, simple(Buffer.from(file))])],
    [
      'EncryptionInfo',
      Buffer.concat([
        label('0400020024000000'),
        whole(header.length),
        header,
        whole(16),
        salt,
        simple(input),
        whole(20),
        simple(hash('sha1', input)),
      ]),
    ],
  ])
}
