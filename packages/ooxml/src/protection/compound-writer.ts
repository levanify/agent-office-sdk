import { joined, longsOf } from './file-cipher.ts'

const endOfChain = 0xfffffffe,
  unused = 0xffffffff,
  tableSector = 0xfffffffd,
  extraSector = 0xfffffffc,
  smallest = 4096,
  smallSector = 64,
  sectorSize = 512,
  entrySize = 128,
  perSector = sectorSize / 4,
  inHeader = 109
const kinds = { folder: 1, stream: 2, root: 5 } as const

class Chains {
  readonly #links: number[] = []
  readonly #body: Uint8Array[] = []
  readonly #unit: number
  constructor(unit: number) {
    this.#unit = unit
  }
  get links(): readonly number[] {
    return this.#links
  }
  get bytes(): Uint8Array {
    return joined(...this.#body)
  }
  put(bytes: Uint8Array): number {
    if (bytes.length === 0) return endOfChain
    const first = this.#links.length,
      count = Math.ceil(bytes.length / this.#unit)
    this.#body.push(bytes, new Uint8Array(count * this.#unit - bytes.length))
    for (let i = 1; i <= count; i++) this.#links.push(i === count ? endOfChain : first + i)
    return first
  }
}
interface Entry {
  readonly name: string
  readonly bytes: Uint8Array | undefined
  readonly inside: readonly Entry[]
}
interface Row {
  readonly entry: Entry
  readonly red: boolean
  readonly left: number
  readonly right: number
  readonly child: number
}
const orderOfNames = (a: Entry, b: Entry): number => {
  const [x, y] = [a.name.toUpperCase(), b.name.toUpperCase()]
  return x.length === y.length ? (x < y ? -1 : 1) : x.length - y.length
}
function entriesOf(parts: ReadonlyMap<string, Uint8Array>): readonly Entry[] {
  const groups = Map.groupBy(parts, ([path]) => path.split('/')[0] ?? '')
  return [...groups]
    .map(([name, all]) => ({
      name,
      bytes: all.find(([path]) => path === name)?.[1],
      inside: entriesOf(
        new Map(all.flatMap(([path, bytes]) => (path === name ? [] : [[path.slice(name.length + 1), bytes]]))),
      ),
    }))
    .sort(orderOfNames)
}
class Rows {
  readonly #all: Row[] = []
  get all(): readonly Row[] {
    return this.#all
  }
  level(entries: readonly Entry[]): number {
    let deepest = 0
    while (2 << deepest <= entries.length) deepest++
    return this.#balanced(entries, 0, deepest)
  }
  #balanced(entries: readonly Entry[], depth: number, deepest: number): number {
    const middle = entries.length >> 1,
      entry = entries[middle]
    if (entry === undefined) return unused
    const left = this.#balanced(entries.slice(0, middle), depth + 1, deepest),
      right = this.#balanced(entries.slice(middle + 1), depth + 1, deepest),
      child = this.level(entry.inside)
    return this.#all.push({ entry, red: depth > 0 && depth === deepest, left, right, child })
  }
}
interface Placed extends Omit<Row, 'entry'> {
  readonly name: string
  readonly kind: number
  readonly first: number
  readonly size: number
  readonly classId?: Uint8Array | undefined
}
function written({ name, kind, red, left, right, child, first, size, classId }: Placed): Uint8Array {
  const out = new Uint8Array(entrySize),
    view = new DataView(out.buffer)
  for (let i = 0; i < name.length; i++) view.setUint16(i * 2, name.charCodeAt(i), true)
  view.setUint16(64, (name.length + 1) * 2, true)
  out[66] = kind
  out[67] = red ? 0 : 1
  out.set(longsOf([left, right, child]), 68)
  if (classId !== undefined) out.set(classId, 80)
  out.set(longsOf([first, size]), 116)
  return out
}
const filled = (values: readonly number[], count: number): Uint8Array =>
  longsOf([...values, ...Array.from({ length: count - values.length }, () => unused)])
const sectorsFor = (longs: number): number => Math.ceil(longs / perSector)

export function writeCompound(parts: ReadonlyMap<string, Uint8Array>, classId?: Uint8Array): Uint8Array {
  const large = new Chains(sectorSize),
    small = new Chains(smallSector),
    rows = new Rows(),
    top = rows.level(entriesOf(parts))
  const placed = rows.all.map(({ entry, ...row }): Uint8Array => {
      const bytes = entry.bytes ?? new Uint8Array(),
        isFolder = entry.bytes === undefined
      return written({
        ...row,
        name: entry.name,
        kind: isFolder ? kinds.folder : kinds.stream,
        first: isFolder ? 0 : (bytes.length < smallest ? small : large).put(bytes),
        size: bytes.length,
      })
    }),
    shared = small.bytes,
    root = written({
      name: 'Root Entry',
      kind: kinds.root,
      red: false,
      left: unused,
      right: unused,
      child: top,
      first: large.put(shared),
      size: shared.length,
      classId,
    }),
    smallCount = sectorsFor(small.links.length),
    smallTable = large.put(filled(small.links, smallCount * perSector)),
    empty = Array.from({ length: (4 - ((placed.length + 1) % 4)) % 4 }, () => {
      const out = new Uint8Array(entrySize)
      out.fill(255, 68, 80)
      return out
    }),
    list = large.put(joined(root, ...placed, ...empty)),
    before = large.links.length
  let tables = 1,
    extra = 0
  while (tables * perSector < before + tables + extra) {
    tables = sectorsFor(before + tables + extra)
    extra = Math.max(0, Math.ceil((tables - inHeader) / (perSector - 1)))
  }
  const own = Array.from({ length: tables }, (_, i) => before + i),
    firstExtra = before + tables,
    links = [...large.links, ...own.map(() => tableSector), ...Array.from({ length: extra }, () => extraSector)],
    more = Array.from({ length: extra }, (_, i) => {
      const at = inHeader + i * (perSector - 1)
      return joined(
        filled(own.slice(at, at + perSector - 1), perSector - 1),
        longsOf([i === extra - 1 ? endOfChain : firstExtra + i + 1]),
      )
    }),
    header = new Uint8Array(sectorSize)
  header.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
  header.set([0x3e, 0, 3, 0, 0xfe, 0xff, 9, 0, 6, 0], 24)
  header.set(
    longsOf([tables, list, 0, smallest, smallTable, smallCount, extra === 0 ? endOfChain : firstExtra, extra]),
    44,
  )
  header.set(filled(own.slice(0, inHeader), inHeader), 76)
  return joined(header, large.bytes, filled(links, tables * perSector), ...more)
}
