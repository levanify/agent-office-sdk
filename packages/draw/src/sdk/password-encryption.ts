import { refuse, type Refusal } from '@office/core'
import {
  BrokenXml,
  LockedFile,
  lockFile,
  NotAnOfficeFile,
  openLocked,
  webCipher,
  type FileCipher,
  type WebCryptography,
} from '@office/ooxml'
import type { OfficeEncryption, ProtectionRequest } from './protected-office.ts'

export interface PasswordKeeper<Key> {
  readonly crypto: WebCryptography<Key>
  readonly password: (request: ProtectionRequest) => Promise<string | undefined>
}
const longestPassword = 255
const lockable = /\.(xlsx|xlsm|xltx|xltm|xlsb|docx|docm|dotx|dotm|pptx|pptm|potx|potm|ppsx|ppsm)$/i

export const takesPassword = (name: string): boolean => lockable.test(name)

async function opened(cipher: FileCipher, file: Uint8Array, password: string): Promise<Uint8Array | Refusal> {
  try {
    return await openLocked(cipher, file, password)
  } catch (problem) {
    if (problem instanceof LockedFile) return refuse(problem.reason, problem.message)
    if (problem instanceof NotAnOfficeFile || problem instanceof BrokenXml) return refuse('invalid', problem.message)
    throw problem
  }
}
export function passwordEncryption<Key>(keeper: PasswordKeeper<Key>): OfficeEncryption {
  const cipher = webCipher(keeper.crypto),
    answers = new WeakMap<ProtectionRequest, Promise<string | undefined>>()
  async function using(
    request: ProtectionRequest,
    work: (password: string) => Promise<Uint8Array | Refusal>,
  ): Promise<Uint8Array | Refusal> {
    if (!takesPassword(request.name))
      return refuse('invalid', 'Only Excel, Word and PowerPoint files of 2007 and later can have a password here')
    const answer = answers.get(request) ?? keeper.password(request)
    answers.set(request, answer)
    const its = await answer
    if (its === undefined || its === '')
      return refuse('not_allowed', `There is no password to ${request.purpose} this file with`)
    return its.length > longestPassword
      ? refuse('invalid', `Office takes passwords of up to ${longestPassword} characters`)
      : work(its)
  }
  return {
    unlock: (file, request) => using(request, (its) => opened(cipher, file, its)),
    lock: (file, request) => using(request, (its) => lockFile(cipher, file, its)),
  }
}
