export interface OldWorkbook {
  readonly savedBy: string
  readonly sheets: readonly {
    readonly name: string
    readonly results: ReadonlyMap<string, string | number | boolean>
  }[]
}

const free = 0xfffffffa,
  errors: ReadonlyMap<number, string> = new Map([
    [0x00, '#NULL!'],
    [0x07, '#DIV/0!'],
    [0x0f, '#VALUE!'],
    [0x17, '#REF!'],
    [0x1d, '#NAME?'],
    [0x24, '#NUM!'],
    [0x2a, '#N/A'],
  ])
export function streamsIn(bytes: Uint8Array): ReadonlyMap<string, Uint8Array> | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (bytes.length < 512 || view.getUint32(0, true) !== 0xe011cfd0) return undefined
  const size = 1 << view.getUint16(30, true),
    small = 1 << view.getUint16(32, true),
    limit = view.getUint32(56, true),
    at = (sector: number): number => (sector + 1) * size
  const listed = Array.from({ length: 109 }, (_, i) => view.getUint32(76 + i * 4, true))
  for (let more = view.getUint32(68, true); more < free;) {
    for (let i = 0; i < size / 4 - 1; i++) listed.push(view.getUint32(at(more) + i * 4, true))
    more = view.getUint32(at(more) + size - 4, true)
  }
  const next = listed
    .filter((s) => s < free)
    .flatMap((s) => Array.from({ length: size / 4 }, (_, i) => view.getUint32(at(s) + i * 4, true)))
  const chain = (first: number): Uint8Array => {
    const all: Uint8Array[] = []
    for (let s = first; s < free && all.length < next.length; s = next[s] ?? free)
      all.push(bytes.subarray(at(s), at(s) + size))
    return new Uint8Array(Buffer.concat(all))
  }
  const folder = chain(view.getUint32(48, true)),
    entries = new DataView(folder.buffer),
    smallNext = chain(view.getUint32(60, true)),
    smallView = new DataView(smallNext.buffer),
    found = new Map<string, Uint8Array>()
  let inside = new Uint8Array()
  for (let entry = 0; entry + 128 <= folder.length; entry += 128) {
    const name = new TextDecoder('utf-16le').decode(
        folder.subarray(entry, entry + Math.max(0, entries.getUint16(entry + 64, true) - 2)),
      ),
      kind = folder[entry + 66],
      first = entries.getUint32(entry + 116, true),
      length = entries.getUint32(entry + 120, true)
    if (kind === 5) inside = new Uint8Array(chain(first))
    if (kind !== 2) continue
    if (length >= limit) {
      found.set(name, chain(first).subarray(0, length))
      continue
    }
    const all: Uint8Array[] = []
    for (let s = first; s < free && s * 4 < smallNext.length; s = smallView.getUint32(s * 4, true))
      all.push(inside.subarray(s * small, (s + 1) * small))
    found.set(name, new Uint8Array(Buffer.concat(all)).subarray(0, length))
  }
  return found
}
const textAt = (bytes: Uint8Array, from: number, count: number, wide: boolean): string =>
  new TextDecoder(wide ? 'utf-16le' : 'latin1').decode(bytes.subarray(from, from + count * (wide ? 2 : 1)))
export function oldWorkbook(bytes: Uint8Array): OldWorkbook | undefined {
  const streams = streamsIn(bytes),
    book = streams?.get('Workbook')
  if (book === undefined) return undefined
  const view = new DataView(book.buffer, book.byteOffset, book.byteLength),
    about = new TextDecoder('latin1').decode(streams?.get('\u0005SummaryInformation') ?? new Uint8Array()),
    begins = new Map<number, Map<string, string | number | boolean>>(),
    sheets: { readonly name: string; readonly results: ReadonlyMap<string, string | number | boolean> }[] = []
  let results = new Map<string, string | number | boolean>(),
    waits: string | undefined
  for (let at = 0; at + 4 <= book.length;) {
    const kind = view.getUint16(at, true),
      length = view.getUint16(at + 2, true),
      from = at + 4
    if (kind === 0x2f) return undefined
    if (kind === 0x85) {
      const name = textAt(book, from + 8, book[from + 6] ?? 0, (book[from + 7] ?? 0) % 2 === 1),
        its = new Map<string, string | number | boolean>()
      begins.set(view.getUint32(from, true), its)
      if (book[from + 5] === 0) sheets.push({ name, results: its })
    }
    if (kind === 0x809) results = begins.get(at) ?? results
    if (kind === 0x06) {
      const key = `${view.getUint16(from, true) + 1}/${view.getUint16(from + 2, true) + 1}`,
        special = view.getUint16(from + 12, true) === 0xffff ? book[from + 6] : undefined,
        held = book[from + 8] ?? 0
      waits = special === 0 ? key : undefined
      if (special === undefined) results.set(key, view.getFloat64(from + 6, true))
      else if (special === 1) results.set(key, held === 1)
      else if (special === 2) results.set(key, errors.get(held) ?? '#ERROR')
      else if (special === 3) results.set(key, '')
    }
    if (kind === 0x207 && waits !== undefined) {
      results.set(waits, textAt(book, from + 3, view.getUint16(from, true), (book[from + 2] ?? 0) % 2 === 1))
      waits = undefined
    }
    at = from + length
  }
  return { savedBy: /Microsoft (?:Macintosh )?Excel/.exec(about)?.[0] ?? '', sheets }
}
