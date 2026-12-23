import { NotAnOfficeFile } from '../package/office-package.ts'
import { lockAgile, openAgile } from './agile-file.ts'
import { isCompound, readCompound } from './compound-file.ts'
import { writeCompound } from './compound-writer.ts'
import { joined, longsOf, type FileCipher } from './file-cipher.ts'
import { LockedFile, wideText } from './password-key.ts'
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

export function needsPassword(bytes: Uint8Array): boolean {
  if (!isCompound(bytes)) return false
  try {
    return readCompound(bytes).has('EncryptedPackage')
  } catch (problem) {
    if (!(problem instanceof NotAnOfficeFile)) throw problem
    return false
  }
}
export async function openLocked(cipher: FileCipher, bytes: Uint8Array, password: string): Promise<Uint8Array> {
  if (!isCompound(bytes))
    throw new NotAnOfficeFile('This file is not locked with a password. Open it as an ordinary file')
  const parts = readCompound(bytes),
    description = parts.get('EncryptionInfo'),
    packed = parts.get('EncryptedPackage')
  if (description === undefined || packed === undefined)
    throw new LockedFile('unsupported', 'This is an older Office file. We cannot open its password protection')
  if (description.length < 8) throw new NotAnOfficeFile('This file is damaged. We cannot read how it was locked')
  const version = [description[0], description[2]].join('.'),
    rest = joined(description.subarray(8))
  if (version === '4.4') return openAgile(cipher, rest, joined(packed), password)
  if (['2.2', '3.2', '4.2'].includes(version)) return openStandard(cipher, rest, joined(packed), password)
  throw new LockedFile('unsupported', 'This file is locked in a way that we cannot open')
}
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
