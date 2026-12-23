import { isRefusal, refuse, type Refusal } from '@office/core'
import type { UsageRightsProvider } from './usage-rights.ts'

export interface ProtectedFile {
  readonly name: string
  readonly key: string
}
export interface ProtectionRequest extends ProtectedFile {
  readonly purpose: 'open' | 'save'
}
export interface OfficeEncryption {
  readonly unlock: (file: Uint8Array, request: ProtectionRequest) => Promise<Uint8Array | Refusal>
  readonly lock: (file: Uint8Array, request: ProtectionRequest) => Promise<Uint8Array | Refusal>
  readonly rights?: UsageRightsProvider
}
export interface FileProtection extends ProtectedFile {
  readonly provider: OfficeEncryption
}
const container: readonly number[] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
const zipped: readonly number[] = [0x50, 0x4b, 0x03, 0x04]
const startsWith = (file: Uint8Array, mark: readonly number[]) => mark.every((byte, i) => file[i] === byte)
const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((byte, i) => byte === b[i])
const why = 'The encryption provider could not process this file. Nothing was changed'
const failed = () => refuse('unsupported', why)
export const isLocked = (file: Uint8Array): boolean => startsWith(file, container)
export const staysProtected = (): Refusal =>
  refuse('not_allowed', 'This file was opened with protection. Write it with exportProtected')

async function asked(work: () => Promise<Uint8Array | Refusal>): Promise<Uint8Array | Refusal> {
  try {
    return await work()
  } catch {
    return refuse('unsupported', why)
  }
}
export async function unlocked(
  file: Uint8Array,
  { provider, name, key }: FileProtection,
): Promise<Uint8Array | Refusal> {
  if (!isLocked(file)) return refuse('invalid', 'This file is not a password-protected Office file')
  const opened = await asked(() => provider.unlock(file.slice(), { name, key, purpose: 'open' }))
  return isRefusal(opened) || startsWith(opened, zipped) ? opened : failed()
}
export async function lockedCopy(
  file: Uint8Array,
  { provider, name, key }: FileProtection,
  lock = provider.lock,
): Promise<Uint8Array | Refusal> {
  const request: ProtectionRequest = { name, key, purpose: 'save' },
    locked = await asked(() => lock(file.slice(), request))
  if (isRefusal(locked)) return locked
  if (!isLocked(locked)) return failed()
  const restored = await asked(() => provider.unlock(locked.slice(), request))
  return isRefusal(restored) || !same(restored, file) ? failed() : locked
}
