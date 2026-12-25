import { CompoundFile, NotReadable } from './compound-file.ts'
import { lettersIn, wideWords, type Words } from './macro-letters.ts'
import { unpacked } from './packed-macros.ts'

export interface MacroModule {
  readonly name: string
  readonly kind: 'module' | 'sheet or workbook, class or form'
  readonly code: string
}
export interface MacroProject {
  readonly modules: readonly MacroModule[]
  readonly locked: boolean
}
const records = {
  codePage: 0x03,
  name: 0x19,
  wideName: 0x47,
  stream: 0x1a,
  offset: 0x31,
  document: 0x22,
  done: 0x2b,
  end: 0x10,
  version: 0x09,
} as const
interface Described {
  readonly name: string
  readonly stream: string
  readonly offset: number
  readonly isDocument: boolean
}
function described(dir: Uint8Array, words: Words): { readonly page: number; readonly modules: readonly Described[] } {
  const view = new DataView(dir.buffer, dir.byteOffset, dir.byteLength),
    modules: Described[] = []
  let page = 1252,
    now: Partial<Described> = {}
  for (let at = 0; at + 6 <= dir.length;) {
    const id = view.getUint16(at, true),
      size = id === records.version ? 6 : view.getUint32(at + 2, true),
      from = at + 6,
      data = dir.subarray(from, from + size)
    if (from + size > dir.length) throw new NotReadable('The list of macros is damaged')
    if (id === records.codePage && size === 2) page = view.getUint16(from, true)
    else if (id === records.name) now = { name: lettersIn(data, page, words) }
    else if (id === records.wideName) now = { ...now, name: wideWords(data) }
    else if (id === records.stream) now = { ...now, stream: lettersIn(data, page, words) }
    else if (id === records.offset && size === 4) now = { ...now, offset: view.getUint32(from, true) }
    else if (id === records.document) now = { ...now, isDocument: true }
    else if (id === records.done && now.name !== undefined) {
      modules.push({
        name: now.name,
        stream: now.stream ?? now.name,
        offset: now.offset ?? 0,
        isDocument: now.isDocument === true,
      })
      now = {}
    } else if (id === records.end) break
    at = from + size
  }
  return { page, modules }
}
const longestOpenKey = 11
const isLocked = (project: string): boolean =>
  (/^DPB="([0-9A-Fa-f]*)"/m.exec(project)?.[1] ?? '').length / 2 > longestOpenKey
const shownCode = (code: string): string =>
  code
    .replaceAll('\r\n', '\n')
    .split('\n')
    .filter((line) => !line.startsWith('Attribute VB_'))
    .join('\n')
    .trim()
export function readMacros(bytes: Uint8Array, words: Words): MacroProject {
  const file = new CompoundFile(bytes),
    dir = file.stream('VBA', 'dir'),
    about = file.stream('PROJECT')
  if (dir === undefined) throw new NotReadable('This file has no list of macros')
  const { page, modules } = described(unpacked(dir), words)
  return {
    locked: about !== undefined && isLocked(lettersIn(about, page, words)),
    modules: modules.map(({ name, stream, offset, isDocument }) => {
      const packed = file.stream('VBA', stream)
      return {
        name,
        kind: isDocument ? 'sheet or workbook, class or form' : 'module',
        code: packed === undefined ? '' : shownCode(lettersIn(unpacked(packed.subarray(offset)), page, words)),
      }
    }),
  }
}
