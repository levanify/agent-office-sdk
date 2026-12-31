import { isUtf8 } from 'node:buffer'
import { refuse, type Refusal } from '@office/core'
import { Schema } from 'effect'
import { limits } from './limits.data.ts'

const quote = 0x22,
  backslash = 0x5c,
  comma = 0x2c,
  startsCode = 0x75,
  opens: readonly number[] = [0x5b, 0x7b],
  closes: readonly number[] = [0x5d, 0x7d],
  Anything = Schema.Unknown
const isHigh = (code: number): boolean => code >= 0xd800 && code < 0xdc00,
  isLow = (code: number): boolean => code >= 0xdc00 && code < 0xe000
const codeAt = (bytes: Buffer, at: number): number =>
  bytes[at] === backslash && bytes[at + 1] === startsCode
    ? Number.parseInt(bytes.toString('latin1', at + 2, at + 6), 16)
    : -1
function whyNot(bytes: Buffer): Refusal | undefined {
  const broken = refuse('invalid', 'A text holds half a character, or the character zero, which no file can hold')
  let values = 0,
    depth = 0,
    isText = false
  if (!isUtf8(bytes)) return refuse('invalid', 'This is not UTF-8')
  for (let at = 0; at < bytes.length; at++) {
    const byte = bytes[at] ?? 0
    if (isText && byte === quote) isText = false
    else if (isText && byte === backslash) {
      const code = codeAt(bytes, at),
        isPair = isHigh(code) && isLow(codeAt(bytes, at + 6))
      if (code === 0 || isLow(code) || (isHigh(code) && !isPair)) return broken
      at += isPair ? 11 : 1
    } else if (isText) continue
    else if (byte === quote) isText = true
    else if (byte === comma) {
      if (++values > limits.json.values)
        return refuse(
          'too_large',
          `One request holds at most ${limits.json.values.toLocaleString('en')} values. Send it in parts`,
        )
    } else if (opens.includes(byte)) {
      if (++depth > limits.json.depth) return refuse('invalid', 'This is nested too deeply')
    } else if (closes.includes(byte)) depth--
  }
  return undefined
}
export function jsonFrom(bytes: Uint8Array | string): unknown {
  const all =
      typeof bytes === 'string' ? Buffer.from(bytes) : Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength),
    no = whyNot(all)
  if (no !== undefined) return no
  try {
    return Schema.decodeUnknownSync(Anything)(JSON.parse(all.toString('utf8')))
  } catch (error) {
    if (error instanceof SyntaxError) return refuse('invalid', 'This is not JSON')
    throw error
  }
}
