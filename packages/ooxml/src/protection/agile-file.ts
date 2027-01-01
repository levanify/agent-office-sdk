import { Result } from 'effect'
import { NotAnOfficeFile, type Damage } from '../xml/damage.ts'
import { attribute, child, childrenOf, element, elementsOf, localName, type Element } from '../xml/element.ts'
import { base64, fromBase64 } from '../xml/base64.ts'
import { bytesOfText, textOfBytes } from '../xml/encoding.ts'
import { xmlFrom } from '../xml/read.ts'
import { writeXml } from '../xml/write.ts'
import { blockSize, joined, longsOf, type Bytes, type FileCipher, type HashName } from './file-cipher.ts'
import { isSame, lockedOtherwise, stretched, unclearLock, wrongPassword, type LockedFile } from './password-key.ts'

const segment = 4096,
  mostTurns = 1_000_000,
  turnsWritten = 100_000,
  space = 'http://schemas.microsoft.com/office/2006/encryption',
  passwordSpace = 'http://schemas.microsoft.com/office/2006/keyEncryptor/password'
type Purpose = 'input' | 'value' | 'key' | 'mac' | 'code'
const purposes: Readonly<Record<Purpose, readonly number[]>> = {
  input: [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79],
  value: [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e],
  key: [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6],
  mac: [0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6],
  code: [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33],
}
const hashes: ReadonlyMap<string, { readonly name: HashName; readonly size: number }> = new Map([
  ['SHA1', { name: 'SHA-1', size: 20 }],
  ['SHA-1', { name: 'SHA-1', size: 20 }],
  ['SHA256', { name: 'SHA-256', size: 32 }],
  ['SHA384', { name: 'SHA-384', size: 48 }],
  ['SHA512', { name: 'SHA-512', size: 64 }],
])
const blocksFor = (size: number): number => Math.ceil(size / blockSize) * blockSize
function sized(bytes: Uint8Array, size: number): Bytes {
  const out = new Uint8Array(size).fill(0x36)
  out.set(bytes.subarray(0, size))
  return out
}
function padded(bytes: Uint8Array): Bytes {
  const out = new Uint8Array(blocksFor(bytes.length))
  out.set(bytes)
  return out
}

interface Lock {
  readonly hash: HashName
  readonly hashSize: number
  readonly keySize: number
  readonly salt: Bytes
}
function bytesAt(from: Element, name: string, size: number): Result.Result<Bytes, NotAnOfficeFile> {
  const said = attribute(from, name) ?? '',
    bytes = /^[A-Za-z0-9+/]+={0,2}$/.test(said) ? fromBase64(said) : undefined
  return bytes?.length === size ? Result.succeed(joined(bytes)) : Result.fail(unclearLock())
}
function lockOf(from: Element): Result.Result<Lock, LockedFile | NotAnOfficeFile> {
  const hash = hashes.get(attribute(from, 'hashAlgorithm') ?? ''),
    bits = Number(attribute(from, 'keyBits'))
  if (
    hash === undefined ||
    attribute(from, 'cipherAlgorithm') !== 'AES' ||
    attribute(from, 'cipherChaining') !== 'ChainingModeCBC' ||
    ![128, 192, 256].includes(bits)
  )
    return Result.fail(lockedOtherwise('This file is locked in a way that we cannot open'))
  const saltSize = Number(attribute(from, 'saltSize'))
  if (
    Number(attribute(from, 'hashSize')) !== hash.size ||
    Number(attribute(from, 'blockSize')) !== blockSize ||
    saltSize !== blockSize
  )
    return Result.fail(unclearLock())
  return Result.map(bytesAt(from, 'saltValue', saltSize), (salt) => ({
    hash: hash.name,
    hashSize: hash.size,
    keySize: bits / 8,
    salt,
  }))
}
const ivFor = async (cipher: FileCipher, lock: Lock, mark: Uint8Array): Promise<Bytes> =>
  sized(await cipher.hash(lock.hash, joined(lock.salt, mark)), blockSize)
const markOf = (purpose: Purpose): Bytes => new Uint8Array(purposes[purpose])
async function keysOf(
  cipher: FileCipher,
  lock: Lock,
  password: string,
  turns: number,
): Promise<(purpose: Purpose) => Promise<Bytes>> {
  const sum = await stretched(cipher, lock.hash, lock.salt, password, turns)
  return async (purpose) => sized(await cipher.hash(lock.hash, joined(sum, markOf(purpose))), lock.keySize)
}
export function lengthOf(packed: Uint8Array): number | undefined {
  if (packed.length < 8 || (packed.length - 8) % blockSize !== 0) return undefined
  const view = new DataView(packed.buffer, packed.byteOffset, 8),
    length = view.getUint32(0, true)
  return view.getUint32(4, true) !== 0 || length === 0 || length > packed.length - 8 ? undefined : length
}

interface Locks {
  readonly lock: Lock
  readonly entry: Lock
  readonly turns: number
  readonly length: number
  readonly said: Readonly<Record<Purpose, Bytes>>
}
const readLocks = (description: Uint8Array, packed: Bytes): Result.Result<Locks, LockedFile | Damage> =>
  Result.gen(function* () {
    const root = yield* xmlFrom(textOfBytes(description)),
      data = child(root, 'keyData'),
      integrity = child(root, 'dataIntegrity'),
      ways = childrenOf(child(root, 'keyEncryptors'), 'keyEncryptor'),
      way = ways.find((one) => attribute(one, 'uri') === passwordSpace),
      access = way === undefined ? undefined : elementsOf(way).find((one) => localName(one.name) === 'encryptedKey')
    if (ways.length > 0 && way === undefined)
      return yield* Result.fail(lockedOtherwise('This file opens with a certificate and not with a password'))
    if (data === undefined || integrity === undefined || access === undefined) return yield* Result.fail(unclearLock())
    const lock = yield* lockOf(data),
      entry = yield* lockOf(access),
      turns = Number(attribute(access, 'spinCount')),
      length = lengthOf(packed)
    if (length === undefined || !Number.isInteger(turns) || turns < 0) return yield* Result.fail(unclearLock())
    if (turns > mostTurns) return yield* Result.fail(lockedOtherwise('Opening this file would take too much work'))
    const said = {
      input: yield* bytesAt(access, 'encryptedVerifierHashInput', blockSize),
      value: yield* bytesAt(access, 'encryptedVerifierHashValue', blocksFor(entry.hashSize)),
      key: yield* bytesAt(access, 'encryptedKeyValue', blocksFor(lock.keySize)),
      mac: yield* bytesAt(integrity, 'encryptedHmacKey', blocksFor(lock.hashSize)),
      code: yield* bytesAt(integrity, 'encryptedHmacValue', blocksFor(lock.hashSize)),
    }
    return { lock, entry, turns, length, said }
  })
export async function openAgile(
  cipher: FileCipher,
  description: Uint8Array,
  packed: Bytes,
  password: string,
): Promise<Result.Result<Bytes, LockedFile | Damage>> {
  const locks = readLocks(description, packed)
  if (Result.isFailure(locks)) return Result.fail(locks.failure)
  const { lock, entry, turns, length, said } = locks.success,
    keyFor = await keysOf(cipher, entry, password, turns),
    given = async (purpose: 'input' | 'value' | 'key'): Promise<Bytes> =>
      cipher.unlock(await keyFor(purpose), entry.salt, said[purpose]),
    check = await cipher.hash(entry.hash, await given('input'))
  if (!isSame(check, (await given('value')).subarray(0, entry.hashSize))) return Result.fail(wrongPassword())
  const key = (await given('key')).slice(0, lock.keySize),
    kept = async (purpose: 'mac' | 'code'): Promise<Bytes> =>
      (await cipher.unlock(key, await ivFor(cipher, lock, markOf(purpose)), said[purpose])).slice(0, lock.hashSize)
  if (!isSame(await cipher.mac(lock.hash, await kept('mac'), packed), await kept('code')))
    return Result.fail(new NotAnOfficeFile({ message: 'This file is damaged or was changed after it was locked' }))
  const file = await throughSegments(cipher, lock, packed.slice(8), (iv, part) => cipher.unlock(key, iv, part))
  return Result.succeed(file.slice(0, length))
}
async function throughSegments(
  cipher: FileCipher,
  lock: Lock,
  bytes: Bytes,
  work: (iv: Bytes, part: Bytes) => Promise<Bytes>,
): Promise<Bytes> {
  const out = new Uint8Array(bytes.length)
  for (let at = 0; at < bytes.length; at += segment)
    out.set(await work(await ivFor(cipher, lock, longsOf([at / segment])), bytes.slice(at, at + segment)), at)
  return out
}

export async function lockAgile(
  cipher: FileCipher,
  file: Uint8Array,
  password: string,
): Promise<{ readonly description: Bytes; readonly packed: Bytes }> {
  const fresh = (): Lock => ({ hash: 'SHA-512', hashSize: 64, keySize: 32, salt: cipher.random(blockSize) }),
    lock = fresh(),
    entry = fresh(),
    key = cipher.random(lock.keySize),
    macKey = cipher.random(lock.hashSize),
    input = cipher.random(blockSize),
    keyFor = await keysOf(cipher, entry, password, turnsWritten),
    body = await throughSegments(cipher, lock, padded(file), (iv, part) => cipher.lock(key, iv, part)),
    packed = joined(longsOf([file.length, 0]), body),
    given = async (purpose: 'input' | 'value' | 'key', bytes: Bytes): Promise<string> =>
      base64(await cipher.lock(await keyFor(purpose), entry.salt, bytes)),
    kept = async (purpose: 'mac' | 'code', bytes: Bytes): Promise<string> =>
      base64(await cipher.lock(key, await ivFor(cipher, lock, markOf(purpose)), bytes)),
    settings = ({ salt }: Lock) => ({
      saltSize: blockSize,
      blockSize,
      keyBits: 256,
      hashSize: 64,
      cipherAlgorithm: 'AES',
      cipherChaining: 'ChainingModeCBC',
      hashAlgorithm: 'SHA512',
      saltValue: base64(salt),
    })
  const description = element('encryption', { xmlns: space, 'xmlns:p': passwordSpace }, [
    element('keyData', settings(lock)),
    element('dataIntegrity', {
      encryptedHmacKey: await kept('mac', macKey),
      encryptedHmacValue: await kept('code', await cipher.mac(lock.hash, macKey, packed)),
    }),
    element('keyEncryptors', {}, [
      element('keyEncryptor', { uri: passwordSpace }, [
        element('p:encryptedKey', {
          spinCount: turnsWritten,
          ...settings(entry),
          encryptedVerifierHashInput: await given('input', input),
          encryptedVerifierHashValue: await given('value', await cipher.hash(entry.hash, input)),
          encryptedKeyValue: await given('key', key),
        }),
      ]),
    ]),
  ])
  return { description: joined(bytesOfText(writeXml(description))), packed }
}
