export function joinXls(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((size, part) => size + part.length, 0))
  let at = 0
  for (const part of parts) {
    out.set(part, at)
    at += part.length
  }
  return out
}
export function words(...values: readonly number[]): Uint8Array {
  const bytes = new Uint8Array(values.length * 2),
    view = new DataView(bytes.buffer)
  for (const [i, value] of values.entries()) view.setUint16(2 * i, value, true)
  return bytes
}
export const long = (value: number) => words(value, value >>> 16)
export function numberBytes(value: number): Uint8Array {
  const bytes = new Uint8Array(8)
  new DataView(bytes.buffer).setFloat64(0, value, true)
  return bytes
}
export function record(type: number, ...parts: readonly Uint8Array[]): Uint8Array {
  const length = parts.reduce((size, part) => size + part.length, 0)
  if (length > 8224) throw RangeError('BIFF8 record exceeds 8224 bytes')
  return joinXls([words(type, length), ...parts])
}
export function unicode(text: string): Uint8Array {
  const bytes = new Uint8Array(2 * text.length)
  const view = new DataView(bytes.buffer)
  for (let i = 0; i < text.length; i++) view.setUint16(2 * i, text.charCodeAt(i), true)
  return bytes
}
export function stringRecords(values: readonly string[], count?: number): Uint8Array {
  const parts: Uint8Array[] = []
  let buffer = new Uint8Array(8224),
    used = 0
  function append(piece: Uint8Array) {
    buffer.set(piece, used)
    used += piece.length
  }
  function flush() {
    parts.push(record(parts.length > 0 ? 0x3c : count === undefined ? 0x207 : 0xfc, buffer.subarray(0, used)))
    buffer = new Uint8Array(8224)
    used = 0
  }
  if (count !== undefined) {
    append(long(count))
    append(long(values.length))
  }
  for (const text of values) {
    if (buffer.length - used < 5) flush()
    append(words(text.length))
    append(Uint8Array.of(1))
    let at = 0
    while (at < text.length) {
      let end = Math.min(text.length, at + Math.floor((buffer.length - used) / 2))
      if (end < text.length && text.charCodeAt(end) >= 0xdc00 && text.charCodeAt(end) <= 0xdfff) end--
      append(unicode(text.slice(at, end)))
      at = end
      if (at < text.length) {
        flush()
        append(Uint8Array.of(1))
      }
    }
  }
  if (used > 0) flush()
  return joinXls(parts)
}
export function compoundFile(stream: Uint8Array): Uint8Array {
  const length = Math.max(4096, stream.length),
    body = Math.ceil(length / 512)
  let fat = 1,
    extra = 0
  while (fat * 128 < body + 1 + fat + extra) {
    fat = Math.ceil((body + 1 + fat + extra) / 128)
    extra = Math.max(0, Math.ceil((fat - 109) / 127))
  }
  const end = 0xfffffffe,
    firstFat = body + 1,
    firstExtra = firstFat + fat
  const out = new Uint8Array((firstExtra + extra + 1) * 512),
    view = new DataView(out.buffer)
  function set(at: number, value: number) {
    view.setUint32(at, value, true)
  }
  out.set(Uint8Array.of(208, 207, 17, 224, 161, 177, 26, 225))
  out.set(words(62, 3, 65534, 9, 6), 24)
  set(44, fat)
  set(56, 4096)
  set(60, end)
  set(68, extra === 0 ? end : firstExtra)
  set(72, extra)
  out.fill(255, 76, 512)
  for (let i = 0; i < Math.min(fat, 109); i++) set(76 + 4 * i, firstFat + i)
  function directory(offset: number, name: string, type: number, start: number, size: number) {
    out.set(unicode(name), offset)
    out.set(words((name.length + 1) * 2), offset + 64)
    out[offset + 66] = type
    out[offset + 67] = 1
    out.fill(255, offset + 68, offset + 80)
    if (type === 5) set(offset + 76, 1)
    set(offset + 116, start)
    set(offset + 120, size)
  }
  directory(512, 'Root Entry', 5, end, 0)
  directory(640, 'Workbook', 2, 1, length)
  out.set(stream, 1024)
  const table = 512 * (firstFat + 1)
  out.fill(255, table)
  set(table, end)
  for (let i = 1; i <= body; i++) set(table + 4 * i, i === body ? end : i + 1)
  for (let i = firstFat; i < firstExtra; i++) set(table + 4 * i, 0xfffffffd)
  for (let i = 0; i < extra; i++) {
    const sector = firstExtra + i,
      start = 512 * (sector + 1)
    set(table + 4 * sector, 0xfffffffc)
    for (let j = 0; j < 127; j++) {
      const index = 109 + 127 * i + j
      if (index < fat) set(start + j * 4, firstFat + index)
    }
    set(start + 508, i === extra - 1 ? end : sector + 1)
  }
  return out
}
