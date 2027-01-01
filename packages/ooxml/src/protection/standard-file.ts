import { Result } from 'effect'
import type { NotAnOfficeFile } from '../xml/damage.ts'
import { lengthOf } from './agile-file.ts'
import { blockSize, joined, longsOf, type Bytes, type FileCipher } from './file-cipher.ts'
import { isSame, lockedOtherwise, stretched, unclearLock, wrongPassword, type LockedFile } from './password-key.ts'

const turns = 50_000,
  hashSize = 20
const keySizes: ReadonlyMap<number, number> = new Map([
  [0x660e, 16],
  [0x660f, 24],
  [0x6610, 32],
])
async function eachBlock(cipher: FileCipher, key: Bytes, blocks: Bytes): Promise<Bytes> {
  const out = await cipher.unlock(key, new Uint8Array(blockSize), blocks)
  for (let i = blockSize; i < out.length; i++) out[i] = (out[i] ?? 0) ^ (blocks[i - blockSize] ?? 0)
  return out
}
export async function openStandard(
  cipher: FileCipher,
  description: Bytes,
  packed: Bytes,
  password: string,
): Promise<Result.Result<Bytes, LockedFile | NotAnOfficeFile>> {
  if (description.length < 4 + 32) return Result.fail(unclearLock())
  const view = new DataView(description.buffer, description.byteOffset, description.byteLength),
    headerSize = view.getUint32(0, true),
    verifier = 4 + headerSize
  if (headerSize < 32 || verifier + 72 > description.length) return Result.fail(unclearLock())
  const keySize = keySizes.get(view.getUint32(12, true))
  if (keySize === undefined || ![0, 0x8004].includes(view.getUint32(16, true)))
    return Result.fail(lockedOtherwise('This file is locked in an old way that we cannot open'))
  if (
    view.getUint32(20, true) !== keySize * 8 ||
    view.getUint32(verifier, true) !== blockSize ||
    view.getUint32(verifier + 36, true) !== hashSize
  )
    return Result.fail(unclearLock())
  const part = (at: number, size: number): Bytes => description.slice(verifier + at, verifier + at + size),
    length = lengthOf(packed)
  if (length === undefined) return Result.fail(unclearLock())
  const sum = await cipher.hash(
      'SHA-1',
      joined(await stretched(cipher, 'SHA-1', part(4, blockSize), password, turns), longsOf([0])),
    ),
    half = async (fill: number): Promise<Bytes> => {
      const bytes = new Uint8Array(64).fill(fill)
      for (const [i, byte] of sum.entries()) bytes[i] = fill ^ byte
      return cipher.hash('SHA-1', bytes)
    },
    key = joined(await half(0x36), await half(0x5c)).slice(0, keySize),
    check = await cipher.hash('SHA-1', await eachBlock(cipher, key, part(20, blockSize)))
  if (!isSame(check, (await eachBlock(cipher, key, part(40, 32))).subarray(0, hashSize)))
    return Result.fail(wrongPassword())
  return Result.succeed((await eachBlock(cipher, key, packed.slice(8))).slice(0, length))
}
