import { joined, type Bytes, type FileCipher, type HashName } from './file-cipher.ts'

export class LockedFile extends Error {
  readonly reason: 'wrong_password' | 'unsupported'
  constructor(reason: LockedFile['reason'], message: string) {
    super(message)
    this.reason = reason
  }
}
export const wrongPassword = (): LockedFile => new LockedFile('wrong_password', 'This password does not open the file')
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
