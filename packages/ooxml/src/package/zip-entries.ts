import { textOfBytes } from '../xml/encoding.ts'
import { leadsOut, partName } from './office-package.ts'

interface Entry {
  readonly name: string
  readonly central: Uint8Array
  readonly local: Uint8Array
  readonly data: Uint8Array
}
const marks = { local: 0x04034b50, central: 0x02014b50, end: 0x06054b50 } as const,
  sizes = { local: 30, central: 46, end: 22 } as const
const viewOf = (bytes: Uint8Array): DataView => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
const largest = 0xffffffff

function endOf(view: DataView): number | undefined {
  for (let at = view.byteLength - sizes.end; at >= 0 && at >= view.byteLength - sizes.end - 0xffff; at--)
    if (view.getUint32(at, true) === marks.end) return at
  return undefined
}
function entriesOf(bytes: Uint8Array): readonly Entry[] | undefined {
  const view = viewOf(bytes),
    end = endOf(view)
  if (end === undefined) return undefined
  const count = view.getUint16(end + 10, true),
    entries: Entry[] = []
  let at = view.getUint32(end + 16, true)
  if (count === 0xffff || at === largest) return undefined
  for (let n = 0; n < count; n++) {
    if (at + sizes.central > bytes.length || view.getUint32(at, true) !== marks.central) return undefined
    const nameLength = view.getUint16(at + 28, true),
      length = sizes.central + nameLength + view.getUint16(at + 30, true) + view.getUint16(at + 32, true)
    const packed = view.getUint32(at + 20, true),
      from = view.getUint32(at + 42, true)
    if (
      packed === largest ||
      from === largest ||
      from + sizes.local > bytes.length ||
      view.getUint32(from, true) !== marks.local
    )
      return undefined
    const start = from + sizes.local + view.getUint16(from + 26, true) + view.getUint16(from + 28, true),
      name = bytes.subarray(at + sizes.central, at + sizes.central + nameLength)
    if (start + packed > bytes.length) return undefined
    const central = bytes.slice(at, at + length),
      flags = view.getUint16(at + 8, true) & ~8,
      local = new Uint8Array(sizes.local + nameLength),
      head = viewOf(local)
    viewOf(central).setUint16(8, flags, true)
    head.setUint32(0, marks.local, true)
    head.setUint16(4, view.getUint16(at + 6, true), true)
    head.setUint16(6, flags, true)
    local.set(bytes.subarray(at + 10, at + 28), 8)
    head.setUint16(26, nameLength, true)
    local.set(name, sizes.local)
    entries.push({ name: textOfBytes(name), central, local, data: bytes.subarray(start, start + packed) })
    at += length
  }
  return entries
}
export function withEntries(zip: Uint8Array, added: Uint8Array): Uint8Array | undefined {
  const old = entriesOf(zip),
    fresh = entriesOf(added)
  if (old === undefined || fresh === undefined || old.some((e) => leadsOut(partName(e.name)))) return undefined
  const names = new Map(fresh.map((e) => [e.name, e])),
    known = new Set(old.map((e) => e.name)),
    all = [...old.map((e) => names.get(e.name) ?? e), ...fresh.filter((e) => !known.has(e.name))]
  const before = all.reduce((sum, e) => sum + e.local.length + e.data.length, 0),
    listed = all.reduce((sum, e) => sum + e.central.length, 0)
  if (all.length >= 0xffff || before >= largest) return undefined
  const out = new Uint8Array(before + listed + sizes.end),
    view = viewOf(out)
  let at = 0,
    list = before
  for (const { central, local, data } of all) {
    out.set(central, list)
    view.setUint32(list + 42, at, true)
    list += central.length
    out.set(local, at)
    out.set(data, at + local.length)
    at += local.length + data.length
  }
  view.setUint32(list, marks.end, true)
  view.setUint16(list + 8, all.length, true)
  view.setUint16(list + 10, all.length, true)
  view.setUint32(list + 12, listed, true)
  view.setUint32(list + 16, before, true)
  return out
}
export interface EntrySize {
  readonly name: string
  readonly isSqueezed: boolean
  readonly size: number
  readonly data: Uint8Array
}
export function sizesIn(zip: Uint8Array): readonly EntrySize[] | undefined {
  return entriesOf(zip)?.map(({ name, central, data }) => {
    const view = viewOf(central)
    return { name, isSqueezed: view.getUint16(10, true) !== 0, size: view.getUint32(24, true), data }
  })
}
export function listedIn(zip: Uint8Array): readonly string[] | undefined {
  return entriesOf(zip)
    ?.map(({ name, central }) => {
      const view = viewOf(central)
      return `${name} ${view.getUint32(16, true)} ${view.getUint32(24, true)}`
    })
    .sort()
}
