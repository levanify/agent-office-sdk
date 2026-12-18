import { inflateSync } from 'node:zlib'
import { NotAnOfficeFile, OfficePackage } from '@office/ooxml'
import { wordsIn } from './marked-words.ts'

const inflated = (bytes: Uint8Array): string => { try { return inflateSync(bytes).toString('latin1') } catch (problem) { if (problem instanceof Error && 'code' in problem) return ''; throw problem } }
function streamsOf(bytes: Uint8Array): string {
  const whole = Buffer.from(bytes), found: string[] = []
  for (let at = whole.indexOf('stream\n'); at >= 0; at = whole.indexOf('stream\n', at + 7)) found.push(inflated(whole.subarray(at + 7, whole.indexOf('endstream', at))))
  return found.join('\n')
}
export function wordsInBytes(bytes: Uint8Array, path = ''): readonly string[] {
  const whole = Buffer.from(bytes), own = [whole.toString('utf8'), whole.toString('utf16le'), whole.subarray(1).toString('utf16le'), ...(whole.subarray(0, 5).toString() === '%PDF-' ? [streamsOf(bytes)] : [])].flatMap(wordsIn).map((word) => `${path} ${word}`)
  if (whole[0] !== 0x50 || whole[1] !== 0x4b) return own
  try {
    const pack = OfficePackage.open(bytes)
    return [...own, ...pack.paths.flatMap((name) => [...wordsIn(name).map((word) => `${path}/${name} ${word}`), ...wordsInBytes(pack.bytes(name) ?? new Uint8Array(), `${path}/${name}`)])]
  } catch (error) { if (error instanceof NotAnOfficeFile) return own; throw error }
}
