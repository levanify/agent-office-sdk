import type { Result } from 'effect'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { attemptOr } from '../xml/attempt.ts'
import { platformZip } from './platform-zip.ts'

const marks = { local: 0x04034b50, central: 0x02014b50, end: 0x06054b50 } as const,
  sizes = { local: 30, central: 46, end: 22 } as const,
  largest = 0xffffffff,
  mostEntries = 0xffff,
  day = 0x00210000,
  utf8 = 0x0800
const viewOf = (bytes: Uint8Array): DataView => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)

export const unpacking = <T>(work: () => T): Result.Result<T, Error> =>
  attemptOr(work, (problem) => (problem instanceof Error && 'code' in problem ? problem : undefined))

interface Listed {
  readonly name: string
  readonly size: number
  readonly originalSize: number
  readonly compression: number
  readonly from: number
}
export function endOfList(view: DataView): number | undefined {
  for (let at = view.byteLength - sizes.end; at >= 0 && at >= view.byteLength - sizes.end - mostEntries; at--)
    if (view.getUint32(at, true) === marks.end) return at
  return undefined
}
function listOf(bytes: Uint8Array): readonly Listed[] | undefined {
  const view = viewOf(bytes),
    end = endOfList(view)
  if (end === undefined) return undefined
  const count = view.getUint16(end + 10, true),
    all: Listed[] = []
  let at = view.getUint32(end + 16, true)
  if (count === mostEntries || at === largest) return undefined
  for (let n = 0; n < count; n++) {
    if (at + sizes.central > bytes.length || view.getUint32(at, true) !== marks.central) return undefined
    const nameLength = view.getUint16(at + 28, true),
      size = view.getUint32(at + 20, true),
      originalSize = view.getUint32(at + 24, true),
      local = view.getUint32(at + 42, true),
      name = bytes.subarray(at + sizes.central, at + sizes.central + nameLength)
    if ([size, originalSize, local].includes(largest) || local + sizes.local > bytes.length) return undefined
    const from = local + sizes.local + view.getUint16(local + 26, true) + view.getUint16(local + 28, true)
    if (from + size > bytes.length) return undefined
    all.push({
      name: strFromU8(name, (view.getUint16(at + 8, true) & utf8) === 0),
      size,
      originalSize,
      compression: view.getUint16(at + 10, true),
      from,
    })
    at += sizes.central + nameLength + view.getUint16(at + 30, true) + view.getUint16(at + 32, true)
  }
  return all
}
export function unzipped(
  bytes: Uint8Array,
  wanted: (file: Pick<Listed, 'name' | 'originalSize'>) => boolean = () => true,
): ReadonlyMap<string, Uint8Array> {
  const native = platformZip(),
    listed = native === undefined ? undefined : listOf(bytes)
  if (native === undefined || listed === undefined || listed.some((f) => f.compression !== 0 && f.compression !== 8))
    return new Map(Object.entries(unzipSync(bytes, { filter: wanted })))
  const found = new Map<string, Uint8Array>()
  for (const file of listed) {
    if (!wanted(file)) continue
    const data = bytes.subarray(file.from, file.from + file.size)
    if (file.compression === 0) found.set(file.name, data.slice())
    else if (file.originalSize === 0) found.set(file.name, new Uint8Array())
    else {
      const out = native.inflateRawSync(data, { maxOutputLength: file.originalSize })
      found.set(file.name, new Uint8Array(out.buffer, out.byteOffset, out.byteLength))
    }
  }
  return found
}

export interface Zippable {
  readonly path: string
  readonly bytes: Uint8Array
  readonly level: 0 | 1 | 6
}
const ascii = /^[\x20-\x7e]*$/
export function zipped(files: readonly Zippable[]): Uint8Array {
  const native = platformZip()
  if (native === undefined || files.length >= mostEntries)
    return zipSync(Object.fromEntries(files.map((f) => [f.path, [f.bytes, { level: f.level }] as const])), {
      mtime: '1980-01-01T00:00:00',
    })
  const { crc32, deflateRawSync } = native
  const packed = files.map(({ path, bytes, level }) => {
    const name = strToU8(path)
    return {
      name,
      flags: ascii.test(path) ? 0 : utf8,
      size: bytes.length,
      check: crc32(bytes),
      isSqueezed: level > 0,
      data: level === 0 ? bytes : deflateRawSync(bytes, { level }),
    }
  })
  const before = packed.reduce((sum, f) => sum + sizes.local + f.name.length + f.data.length, 0),
    listed = packed.reduce((sum, f) => sum + sizes.central + f.name.length, 0)
  if (before + listed >= largest) throw new RangeError('The file is too large to be packed')
  const out = new Uint8Array(before + listed + sizes.end),
    view = viewOf(out)
  let at = 0,
    list = before
  const head = (to: number, f: (typeof packed)[number]): void => {
    view.setUint16(to, 20, true)
    view.setUint16(to + 2, f.flags, true)
    view.setUint16(to + 4, f.isSqueezed ? 8 : 0, true)
    view.setUint32(to + 6, day, true)
    view.setUint32(to + 10, f.check, true)
    view.setUint32(to + 14, f.data.length, true)
    view.setUint32(to + 18, f.size, true)
    view.setUint16(to + 22, f.name.length, true)
  }
  for (const f of packed) {
    view.setUint32(at, marks.local, true)
    head(at + 4, f)
    out.set(f.name, at + sizes.local)
    out.set(f.data, at + sizes.local + f.name.length)
    view.setUint32(list, marks.central, true)
    view.setUint16(list + 4, 20, true)
    head(list + 6, f)
    view.setUint32(list + 42, at, true)
    out.set(f.name, list + sizes.central)
    at += sizes.local + f.name.length + f.data.length
    list += sizes.central + f.name.length
  }
  view.setUint32(list, marks.end, true)
  view.setUint16(list + 8, packed.length, true)
  view.setUint16(list + 10, packed.length, true)
  view.setUint32(list + 12, listed, true)
  view.setUint32(list + 16, before, true)
  return out
}
