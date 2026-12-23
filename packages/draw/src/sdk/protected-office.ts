import { isRefusal, refuse, type Refusal } from '@office/core'

export interface OfficeEncryption {
  readonly unlock: (file: Uint8Array, keyHandle: string) => Promise<Uint8Array | undefined>
  readonly lock: (file: Uint8Array, keyHandle: string) => Promise<Uint8Array | undefined>
}
export interface FileProtection {
  readonly provider: OfficeEncryption
  readonly keyHandle: string
}
const container: readonly number[] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
const zipped: readonly number[] = [0x50, 0x4b, 0x03, 0x04]
const startsWith = (file: Uint8Array, mark: readonly number[]) => mark.every((byte, i) => file[i] === byte)
const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((byte, i) => byte === b[i])
const why = 'The encryption provider could not process this file. Nothing was changed'
const failed = () => refuse('unsupported', why)

async function asked(work: () => Promise<Uint8Array | undefined>): Promise<Uint8Array | undefined | Refusal> {
  try {
    return await work()
  } catch {
    return refuse('unsupported', why)
  }
}
export async function unlocked(
  file: Uint8Array,
  { provider, keyHandle }: FileProtection,
): Promise<Uint8Array | Refusal> {
  if (!startsWith(file, container)) return refuse('invalid', 'This file is not a password-protected Office file')
  const opened = await asked(() => provider.unlock(file.slice(), keyHandle))
  if (opened === undefined) return refuse('not_allowed', 'This key does not open the file. Nothing was changed')
  if (isRefusal(opened)) return opened
  return startsWith(opened, zipped) ? opened : failed()
}
export async function lockedCopy(
  file: Uint8Array,
  { provider, keyHandle }: FileProtection,
): Promise<Uint8Array | Refusal> {
  const locked = await asked(() => provider.lock(file.slice(), keyHandle))
  if (isRefusal(locked)) return locked
  if (locked === undefined || !startsWith(locked, container)) return failed()
  const restored = await asked(() => provider.unlock(locked.slice(), keyHandle))
  return restored === undefined || isRefusal(restored) || !same(restored, file) ? failed() : locked
}
