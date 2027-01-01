import { Result } from 'effect'
import { NotAnOfficeFile, type Damage } from '../xml/damage.ts'
import { lockAgile, openAgile } from './agile-file.ts'
import { compoundFrom, isCompound } from './compound-file.ts'
import { writeCompound } from './compound-writer.ts'
import { joined, longsOf, type FileCipher } from './file-cipher.ts'
import { lockedOtherwise, unclearLock, wideText, type LockedFile } from './password-key.ts'
import { openStandard } from './standard-file.ts'

const spaceName = 'StrongEncryptionDataSpace',
  transformName = 'StrongEncryptionTransform',
  spaces = '\u0006DataSpaces/'
function sized(text: string): Uint8Array {
  const bytes = wideText(text)
  return joined(longsOf([bytes.length]), bytes, new Uint8Array((4 - (bytes.length % 4)) % 4))
}
const versions = (): Uint8Array => longsOf([1, 1, 1])
function spaceParts(): ReadonlyMap<string, Uint8Array> {
  const id = sized('{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}'),
    entry = joined(longsOf([1, 0]), sized('EncryptedPackage'), sized(spaceName))
  return new Map([
    [spaces + 'Version', joined(sized('Microsoft.Container.DataSpaces'), versions())],
    [spaces + 'DataSpaceMap', joined(longsOf([8, 1, entry.length + 4]), entry)],
    [spaces + 'DataSpaceInfo/' + spaceName, joined(longsOf([8, 1]), sized(transformName))],
    [
      spaces + 'TransformInfo/' + transformName + '/\u0006Primary',
      joined(
        longsOf([id.length + 8, 1]),
        id,
        sized('Microsoft.Container.EncryptionTransform'),
        versions(),
        longsOf([0, 0, 0, 4]),
      ),
    ],
  ])
}

export const needsPassword = (bytes: Uint8Array): boolean =>
  isCompound(bytes) && Result.getOrUndefined(compoundFrom(bytes))?.has('EncryptedPackage') === true
export async function unlockedFrom(
  cipher: FileCipher,
  bytes: Uint8Array,
  password: string,
): Promise<Result.Result<Uint8Array, LockedFile | Damage>> {
  if (!isCompound(bytes))
    return Result.fail(
      new NotAnOfficeFile({ message: 'This file is not locked with a password. Open it as an ordinary file' }),
    )
  const parts = compoundFrom(bytes)
  if (Result.isFailure(parts)) return Result.fail(parts.failure)
  const description = parts.success.get('EncryptionInfo'),
    packed = parts.success.get('EncryptedPackage')
  if (description === undefined || packed === undefined)
    return Result.fail(lockedOtherwise('This is an older Office file. We cannot open its password protection'))
  if (description.length < 8) return Result.fail(unclearLock())
  const version = [description[0], description[2]].join('.'),
    rest = joined(description.subarray(8))
  if (version === '4.4') return openAgile(cipher, rest, joined(packed), password)
  if (['2.2', '3.2', '4.2'].includes(version)) return openStandard(cipher, rest, joined(packed), password)
  return Result.fail(lockedOtherwise('This file is locked in a way that we cannot open'))
}
export const openLocked = async (cipher: FileCipher, bytes: Uint8Array, password: string): Promise<Uint8Array> =>
  Result.getOrThrow(await unlockedFrom(cipher, bytes, password))
export async function lockFile(cipher: FileCipher, file: Uint8Array, password: string): Promise<Uint8Array> {
  const { description, packed } = await lockAgile(cipher, file, password)
  return writeCompound(
    new Map([
      ...spaceParts(),
      ['EncryptionInfo', joined(new Uint8Array([4, 0, 4, 0, 0x40, 0, 0, 0]), description)],
      ['EncryptedPackage', packed],
    ]),
  )
}
