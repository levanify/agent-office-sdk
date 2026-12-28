import { NotAnOfficeFile } from '@office/ooxml'

export function badXls(reason: string): never {
  throw new NotAnOfficeFile('Cannot import this XLS file. ' + reason)
}
const end = 0xfffffffe,
  free = 0xffffffff
export function workbookStream(bytes: Uint8Array): Uint8Array {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const word = (at: number) => view.getUint16(at, true)
  const long = (at: number) => view.getUint32(at, true)
  if (bytes.length < 512 || long(0) !== 0xe011cfd0 || long(4) !== 0xe11ab1a1)
    badXls('Expected an Excel 97–2003 compound document.')
  const shift = word(30)
  if (
    word(28) !== 65534 ||
    word(32) !== 6 ||
    long(56) !== 4096 ||
    !((word(26) === 3 && shift === 9) || (word(26) === 4 && shift === 12))
  )
    badXls('Unsupported compound storage layout.')
  const size = 1 << shift,
    total = Math.ceil(bytes.length / size) - 1
  if (bytes.length > 128 * 1024 * 1024) badXls('The file is over 128 MiB.')
  const used = new Set<number>()
  function sector(index: number, needed = size) {
    if (index >= total || used.has(index)) badXls('A sector is missing or reused.')
    used.add(index)
    const from = (index + 1) * size
    if (from + needed > bytes.length) badXls('Truncated storage.')
    return from
  }
  const allocation: number[] = []
  const count = long(44)
  if (count === 0 || count > Math.ceil(total / (size / 4))) badXls('Invalid allocation table size.')
  function table(start: number, entries: number) {
    for (let j = 0; j < entries && allocation.length < (count * size) / 4; j++) {
      const from = sector(long(start + 4 * j))
      for (let i = 0; i < size; i += 4) allocation.push(long(from + i))
    }
  }
  table(76, 109)
  let next = long(68)
  for (let j = 0; j < long(72); j++) {
    const start = sector(next)
    table(start, size / 4 - 1)
    next = long(start + size - 4)
  }
  if (allocation.length !== (count * size) / 4) badXls('Incomplete allocation table.')
  function chain(index: number, length?: number) {
    const offsets: number[] = []
    while (index !== end && (length === undefined || offsets.length * size < length)) {
      const needed = length === undefined ? size : Math.min(size, Math.max(0, length - offsets.length * size))
      offsets.push(sector(index, needed))
      if (length === undefined && offsets.length * size > 512 * 1024) badXls('The file directory is too large.')
      index = allocation[index] ?? badXls('Incomplete stream chain.')
    }
    if (length !== undefined && Math.ceil(length / size) !== offsets.length)
      badXls('Stream size does not match its allocation.')
    const result = new Uint8Array(offsets.length * size)
    for (const [i, from] of offsets.entries()) result.set(bytes.subarray(from, from + size), i * size)
    return result.subarray(0, length)
  }
  const directory = chain(long(48))
  const listing = new DataView(directory.buffer, directory.byteOffset, directory.length)
  const item = (offset: number) => listing.getUint32(offset, true)
  if (directory[66] !== 5) badXls('Missing root directory.')
  const pending = [item(76)],
    visited = new Set<number>()
  const found = new Map<string, number>()
  while (pending.length > 0) {
    const id = pending.pop()
    if (id === undefined || id === free) continue
    const at = id * 128
    if (visited.has(id) || at + 128 > directory.length) badXls('Invalid directory reference.')
    visited.add(id)
    pending.push(item(at + 68), item(at + 72))
    const length = listing.getUint16(at + 64, true)
    if (length < 2 || length > 64 || length % 2 !== 0) badXls('Invalid stream name.')
    let label = ''
    for (let j = 0; j < length - 2; j += 2) label += String.fromCharCode(listing.getUint16(at + j, true))
    const name = label.toLowerCase()
    if (name === 'encryptedpackage' || name === 'encryptioninfo') badXls('Encrypted files cannot be converted.')
    if (name === 'workbook' || name === 'book') {
      if (found.has(name) || directory[at + 66] !== 2) badXls('Ambiguous workbook stream.')
      found.set(name, at)
    }
  }
  const selected = found.get('workbook') ?? found.get('book')
  if (selected === undefined) badXls('No workbook stream.')
  const length = item(selected + 120),
    first = item(selected + 116)
  if (item(selected + 124) !== 0 || length === 0) badXls('Invalid workbook length.')
  if (length >= 4096) return chain(first, length)
  const packed = chain(item(116), item(120))
  const small = chain(long(60), long(64) * size)
  const links = new DataView(small.buffer, small.byteOffset, small.length)
  const out = new Uint8Array(length)
  let index = first
  for (let i = 0; i < length; i += 64) {
    const at = index * 64
    if (index * 4 + 4 > small.length || at + 64 > packed.length) badXls('Invalid mini stream sector.')
    out.set(packed.subarray(at, at + Math.min(64, length - i)), i)
    index = links.getUint32(index * 4, true)
  }
  if (index !== end) badXls('Invalid mini stream chain.')
  return out
}
