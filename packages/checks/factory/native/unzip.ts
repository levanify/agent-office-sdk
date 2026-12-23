import { crc32, inflateRawSync } from 'node:zlib'

const ending = 0x06054b50,
  listed = 0x02014b50,
  local = 0x04034b50
export function unzip(bytes: Uint8Array): ReadonlyMap<string, Uint8Array> {
  const file = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength),
    found = new Map<string, Uint8Array>()
  let end = file.length - 22
  while (end >= 0 && file.readUInt32LE(end) !== ending) end--
  if (end < 0) throw new Error('This is not a zip file')
  let at = file.readUInt32LE(end + 16)
  for (let n = file.readUInt16LE(end + 10); n > 0; n--) {
    if (file.readUInt32LE(at) !== listed) throw new Error('The list of parts is damaged')
    const method = file.readUInt16LE(at + 10),
      check = file.readUInt32LE(at + 16),
      size = file.readUInt32LE(at + 20),
      named = file.readUInt16LE(at + 28),
      start = file.readUInt32LE(at + 42),
      name = file.toString('utf8', at + 46, at + 46 + named)
    if (file.readUInt32LE(start) !== local) throw new Error(name + ' is not where the list says')
    const from = start + 30 + file.readUInt16LE(start + 26) + file.readUInt16LE(start + 28),
      packed = file.subarray(from, from + size),
      part = method === 0 ? packed : inflateRawSync(packed)
    if (crc32(part) !== check) throw new Error(name + ' is damaged')
    if (!name.endsWith('/')) found.set(name.replace(/^\//, ''), new Uint8Array(part))
    at += 46 + named + file.readUInt16LE(at + 30) + file.readUInt16LE(at + 32)
  }
  return found
}
