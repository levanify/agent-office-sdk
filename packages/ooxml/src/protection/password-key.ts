import { Schema } from 'effect'
import { NotAnOfficeFile } from '../xml/damage.ts'
import { joined, type Bytes, type FileCipher, type HashName } from './file-cipher.ts'

export class LockedFile extends Schema.TaggedError<LockedFile, { readonly brand: unique symbol }>()('LockedFile', {
  reason: Schema.Literals(['wrong_password', 'unsupported']),
  message: Schema.String,
}) {}
export const wrongPassword = (): LockedFile =>
  new LockedFile({ reason: 'wrong_password', message: 'This password does not open the file' })
export const lockedOtherwise = (message: string): LockedFile => new LockedFile({ reason: 'unsupported', message })
export const unclearLock = (): NotAnOfficeFile =>
  new NotAnOfficeFile({ message: 'This file is damaged. We cannot read how it was locked' })
export function wideText(text: string): Bytes {
  const out = new Uint8Array(text.length * 2),
    view = new DataView(out.buffer)
  for (let i = 0; i < text.length; i++) view.setUint16(i * 2, text.charCodeAt(i), true)
  return out
}
export async function stretched(
  cipher: FileCipher,
  name: HashName,
  salt: Bytes,
  password: string,
  turns: number,
): Promise<Bytes> {
  let sum = await cipher.hash(name, joined(salt, wideText(password)))
  const turn = new Uint8Array(4 + sum.length),
    view = new DataView(turn.buffer)
  for (let i = 0; i < turns; i++) {
    view.setUint32(0, i, true)
    turn.set(sum, 4)
    sum = await cipher.hash(name, turn)
  }
  return sum
}
export const isSame = (a: Uint8Array, b: Uint8Array): boolean =>
  a.length === b.length && a.reduce((all, byte, i) => all | (byte ^ (b[i] ?? 0)), 0) === 0
