import { refuse, type Refusal } from '@office/core'
import {
  BrokenXml,
  LockedFile,
  lockFile,
  NotAnOfficeFile,
  openLocked,
  webCipher,
  type WebCryptography,
} from '@office/ooxml'
import type { Left } from '../file/office-file.ts'

export interface EncryptedFile {
  readonly name: string
  readonly key: string
}
export interface PasswordRequest extends EncryptedFile {
  readonly purpose: 'open' | 'save'
}
export interface FileSecrets<Key> {
  readonly crypto: WebCryptography<Key>
  readonly password: (request: PasswordRequest) => Promise<string | undefined>
}
const longestPassword = 255
export const encryptedNote = 'This file was opened with a password. Ordinary copies of it are not encrypted.'

async function passwordFor<Key>(
  { name, key }: EncryptedFile,
  purpose: PasswordRequest['purpose'],
  secrets: FileSecrets<Key>,
): Promise<string | Refusal> {
  if (!/\.(xlsx|xlsm|xltx|xlsb)$/i.test(name))
    return refuse('invalid', 'Only XLSX, XLSM, XLTX and XLSB files can be locked with a password here')
  const password = await secrets.password({ name, key, purpose })
  return password === undefined || password === ''
    ? refuse('not_allowed', `There is no password to ${purpose} this file with`)
    : password
}
export async function unlocked<Key>(
  source: Uint8Array,
  file: EncryptedFile,
  secrets: FileSecrets<Key>,
): Promise<Uint8Array | Refusal> {
  const bytes = source.slice(),
    password = await passwordFor(file, 'open', secrets)
  if (typeof password !== 'string') return password
  try {
    return await openLocked(webCipher(secrets.crypto), bytes, password)
  } catch (problem) {
    if (problem instanceof LockedFile) return refuse(problem.reason, problem.message)
    if (problem instanceof NotAnOfficeFile || problem instanceof BrokenXml) return refuse('invalid', problem.message)
    throw problem
  }
}
export async function locked<Key>(left: Left, file: EncryptedFile, secrets: FileSecrets<Key>): Promise<Left | Refusal> {
  const password = await passwordFor(file, 'save', secrets)
  if (typeof password !== 'string') return password
  if (password.length > longestPassword)
    return refuse('invalid', `Excel takes passwords of up to ${longestPassword} characters`)
  return { ...left, bytes: await lockFile(webCipher(secrets.crypto), left.bytes, password) }
}
