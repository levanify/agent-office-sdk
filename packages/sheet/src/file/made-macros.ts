const sector = 512,
  end = 0xfffffffe,
  free = 0xffffffff
const letters = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0))
const joined = (parts: readonly Uint8Array[]): Uint8Array => Uint8Array.from(parts.flatMap((p) => [...p]))
const short = (n: number): Uint8Array => Uint8Array.of(n & 255, (n >> 8) & 255)
const long = (n: number): Uint8Array => Uint8Array.of(n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255)
function packed(bytes: Uint8Array): Uint8Array {
  const chunks: Uint8Array[] = [Uint8Array.of(1)]
  for (let at = 0; at < bytes.length; at += 3_000) {
    const part = bytes.subarray(at, at + 3_000),
      groups: Uint8Array[] = []
    for (let i = 0; i < part.length; i += 8) groups.push(Uint8Array.of(0), part.subarray(i, i + 8))
    const body = joined(groups)
    chunks.push(short(0xb000 | (body.length - 1)), body)
  }
  return joined(chunks)
}
const record = (id: number, data: Uint8Array): Uint8Array => joined([short(id), long(data.length), data])
interface Written {
  readonly name: string
  readonly kind: number
  readonly bytes: Uint8Array
  readonly child: number
  readonly right: number
}
function entry({ name, kind, child, right }: Written, start: number, size: number): Uint8Array {
  const bytes = new Uint8Array(128)
  bytes.set(joined(Array.from(name, (c) => short(c.charCodeAt(0)))))
  bytes.set(short(2 * name.length + 2), 64)
  bytes.set([kind, 1], 66)
  bytes.set(joined([long(free), long(right), long(child)]), 68)
  bytes.set(joined([long(start), long(size)]), 116)
  return bytes
}
const numbers = (values: readonly number[], count: number): Uint8Array =>
  joined(Array.from({ length: count }, (_, i) => long(values[i] ?? free)))
export function madeMacros(
  modules: Readonly<Record<string, string>>,
  { documents = [], locked = false }: { readonly documents?: readonly string[]; readonly locked?: boolean } = {},
): Uint8Array {
  const all = [...documents.map((name) => [name, ''] as const), ...Object.entries(modules)],
    dir = joined([
      record(0x03, short(1252)),
      joined([short(0x09), long(4), long(1), short(1)]),
      ...all.flatMap(([name]) => [
        record(0x19, letters(name)),
        record(0x1a, letters(name)),
        record(0x31, long(0)),
        record(documents.includes(name) ? 0x22 : 0x21, new Uint8Array()),
        record(0x2b, new Uint8Array()),
      ]),
      record(0x10, new Uint8Array()),
    ]),
    streams = [
      { name: 'dir', bytes: packed(dir) },
      ...all.map(([name, code]) => ({
        name,
        bytes: packed(letters(`Attribute VB_Name = "${name}"\r\n${code.replaceAll('\n', '\r\n')}`)),
      })),
    ],
    project = letters(`ID="{0}"\r\nDPB="${locked ? 'AB'.repeat(36) : 'CDCFDB2367E868E868E8'}"\r\n`),
    written: readonly Written[] = [
      { name: 'Root Entry', kind: 5, bytes: new Uint8Array(), child: 1, right: free },
      { name: 'VBA', kind: 1, bytes: new Uint8Array(), child: 3, right: 2 },
      { name: 'PROJECT', kind: 2, bytes: project, child: free, right: free },
      ...streams.map(({ name, bytes }, i) => ({
        name,
        kind: 2,
        bytes,
        child: free,
        right: i + 1 < streams.length ? i + 4 : free,
      })),
    ]
  const small: Uint8Array[] = [],
    links: number[] = [],
    starts = written.map(({ bytes }) => {
      if (bytes.length === 0) return end
      const from = links.length,
        count = Math.ceil(bytes.length / 64),
        whole = new Uint8Array(count * 64)
      whole.set(bytes)
      small.push(whole)
      for (let i = 1; i <= count; i++) links.push(i === count ? end : from + i)
      return from
    }),
    mini = joined(small),
    chain: number[] = [0xfffffffd],
    body: Uint8Array[] = []
  const stored = (bytes: Uint8Array): number => {
    const from = chain.length,
      count = Math.max(1, Math.ceil(bytes.length / sector)),
      whole = new Uint8Array(count * sector)
    whole.set(bytes)
    body.push(whole)
    for (let i = 1; i <= count; i++) chain.push(i === count ? end : from + i)
    return from
  }
  const root = stored(mini),
    smallTable = stored(numbers(links, 128 * Math.ceil(links.length / 128))),
    directory = stored(
      joined(
        written.map((one, i) =>
          i === 0 ? entry(one, root, mini.length) : entry(one, starts[i] ?? end, one.bytes.length),
        ),
      ),
    ),
    head = new Uint8Array(sector)
  head.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
  head.set(joined([short(0x3e), short(3), short(0xfffe), short(9), short(6)]), 24)
  head.set(joined([long(1), long(directory), long(0), long(4_096), long(smallTable), long(1), long(end), long(0)]), 44)
  head.set(numbers([0], 109), 76)
  return joined([head, numbers(chain, 128), ...body])
}
