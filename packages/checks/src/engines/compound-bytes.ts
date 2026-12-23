const last = 0xfffffffe,
  none = 0xffffffff
interface Row {
  readonly name: string
  readonly kind: number
  readonly next: number
  readonly child: number
  readonly start: number
  readonly size: number
}
function numbers(values: readonly number[]): Buffer {
  const out = Buffer.alloc(values.length * 4)
  for (const [i, value] of values.entries()) out.writeUInt32LE(value >>> 0, i * 4)
  return out
}
const filled = (bytes: Uint8Array, size: number, fill = 0) =>
  Buffer.concat([bytes, Buffer.alloc((size - (bytes.length % size)) % size, fill)])
function row({ name, kind, next, child, start, size }: Row): Buffer {
  const out = Buffer.alloc(128)
  out.write(name, 0, 'utf16le')
  out.writeUInt16LE((name.length + 1) * 2, 64)
  out[66] = kind
  out[67] = 1
  numbers([none, next, child]).copy(out, 68)
  numbers([start, size]).copy(out, 116)
  return out
}
function store(unit: number) {
  const links: number[] = [],
    body: Buffer[] = []
  return {
    links,
    body,
    put: (bytes: Uint8Array) => {
      const start = links.length,
        whole = filled(bytes, unit),
        count = whole.length / unit
      body.push(whole)
      for (let i = 1; i <= count; i++) links.push(i === count ? last : start + i)
      return start
    },
  }
}
export function flatCompound(parts: ReadonlyMap<string, Uint8Array>): Uint8Array {
  const { links, body, put } = store(512),
    short = store(64)
  const names = [...parts].sort(([a], [b]) =>
      a.length === b.length ? (a.toUpperCase() < b.toUpperCase() ? -1 : 1) : a.length - b.length,
    ),
    rows = names.map(([name, bytes], i) =>
      row({
        name,
        kind: 2,
        next: i === names.length - 1 ? none : i + 2,
        child: none,
        start: bytes.length < 4096 ? short.put(bytes) : put(bytes),
        size: bytes.length,
      }),
    ),
    small = Buffer.concat(short.body),
    root = row({
      name: 'Root Entry',
      kind: 5,
      next: none,
      child: 1,
      start: small.length === 0 ? last : put(small),
      size: small.length,
    }),
    shortTable = filled(numbers(short.links), 512, 255),
    shortAt = small.length === 0 ? last : put(shortTable),
    listAt = put(Buffer.concat([root, ...rows])),
    tables = Math.ceil((links.length + 1) / 127),
    firstTable = links.length
  for (let i = 0; i < tables; i++) links.push(0xfffffffd)
  const head = Buffer.alloc(512, 255)
  head.fill(0, 0, 76)
  Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(head)
  Buffer.from('3e000300feff09000600', 'hex').copy(head, 24)
  numbers([tables, listAt, 0, 4096, shortAt, shortTable.length / 512, last, 0]).copy(head, 44)
  numbers(Array.from({ length: tables }, (_, i) => firstTable + i)).copy(head, 76)
  return Buffer.concat([head, ...body, filled(numbers(links), 512, 255)])
}

interface Listed {
  readonly path: string
  readonly bytes: Uint8Array
}
export function compoundParts(file: Uint8Array): readonly Listed[] {
  const all = Buffer.from(file),
    whole = (at: number) => all.readUInt32LE(at),
    sector = (i: number) => all.subarray((i + 1) * 512, (i + 2) * 512),
    longs = (bytes: Buffer) => Array.from({ length: bytes.length / 4 }, (_, i) => bytes.readUInt32LE(i * 4)),
    tables = longs(all.subarray(76, 512))
  for (let at = whole(68); at !== last;) {
    const more = longs(sector(at))
    tables.push(...more.slice(0, 127))
    at = more[127] ?? last
  }
  const links = tables.slice(0, whole(44)).flatMap((i) => longs(sector(i))),
    chain = (from: number, table: readonly number[], read: (i: number) => Buffer) => {
      const found: Buffer[] = []
      for (let i = from; i !== last; i = table[i] ?? none) {
        if (i === none || found.length > table.length) throw new Error('Broken chain')
        found.push(read(i))
      }
      return Buffer.concat(found)
    },
    list = chain(whole(48), links, sector),
    small = chain(list.readUInt32LE(116), links, sector),
    shortLinks = longs(chain(whole(60), links, sector)),
    found: Listed[] = []
  const visit = (i: number, folder: string, least: string, most: string): number => {
    if (i === none) return 0
    const at = i * 128,
      name = list.toString('utf16le', at, at + list.readUInt16LE(at + 64) - 2),
      red = list[at + 67] === 0,
      key = String(name.length).padStart(2, '0') + name.toUpperCase(),
      from = list.readUInt32LE(at + 116),
      size = list.readUInt32LE(at + 120),
      [left = none, right = none, child = none] = longs(list.subarray(at + 68, at + 80))
    if (key <= least || key >= most) throw new Error(`${name} is out of order`)
    const depth = visit(left, folder, least, key)
    if (depth !== visit(right, folder, key, most)) throw new Error('The list of parts is not balanced')
    if (red && [left, right].some((side) => side !== none && list[side * 128 + 67] === 0))
      throw new Error('Two red parts follow each other')
    if (list[at + 66] === 1) visit(child, folder + name + '/', '', '~')
    else
      found.push({
        path: folder + name,
        bytes: (size < 4096
          ? chain(from, shortLinks, (n) => small.subarray(n * 64, n * 64 + 64))
          : chain(from, links, sector)
        ).subarray(0, size),
      })
    return depth + (red ? 0 : 1)
  }
  visit(list.readUInt32LE(76), '', '', '~')
  return found
}
