import { Buffer } from 'node:buffer'

const sector = 512,
  end = 0xfffffffe,
  free = 0xffffffff
export interface StoredPart {
  readonly name: string
  readonly bytes: Buffer
}
export function oldStorage(parts: readonly StoredPart[]): Buffer {
  const streams = parts.map(({ name, bytes }) => ({
      name,
      bytes: Buffer.concat([
        bytes,
        Buffer.alloc(Math.max(4096, Math.ceil(bytes.length / sector) * sector) - bytes.length),
      ]),
    })),
    folders = Math.ceil((streams.length + 1) / 4),
    content = folders + streams.reduce((sum, { bytes }) => sum + bytes.length / sector, 0),
    tables = Math.ceil((content + 8) / 127),
    file = Buffer.alloc((1 + tables + content) * sector),
    links: number[] = Array.from({ length: tables }, () => 0xfffffffd)
  const chain = (count: number): number => {
    const first = links.length
    for (let i = 1; i <= count; i++) links.push(i === count ? end : first + i)
    return first
  }
  file.write('d0cf11e0a1b11ae1', 0, 'hex')
  for (const [at, value] of [
    [24, 62],
    [26, 3],
    [28, 0xfffe],
    [30, 9],
    [32, 6],
  ] as const)
    file.writeUInt16LE(value, at)
  const directory = chain(folders)
  for (const [at, value] of [
    [44, tables],
    [48, directory],
    [56, 4096],
    [60, end],
    [68, end],
  ] as const)
    file.writeUInt32LE(value, at)
  file.fill(255, 76, sector)
  for (let i = 0; i < tables; i++) file.writeUInt32LE(i, 76 + 4 * i)
  const entry = (
    index: number,
    name: string,
    kind: number,
    inside: number,
    next: number,
    first: number,
    size: number,
  ): void => {
    const at = (1 + directory) * sector + 128 * index
    file.write(name, at, 'utf16le')
    file.writeUInt16LE(2 * name.length + 2, at + 64)
    file.writeUInt8(kind, at + 66)
    file.writeUInt8(1, at + 67)
    for (const [offset, value] of [
      [68, free],
      [72, next],
      [76, inside],
      [116, first],
      [120, size],
    ] as const)
      file.writeUInt32LE(value, at + offset)
  }
  entry(0, 'Root Entry', 5, 1, free, end, 0)
  streams.forEach(({ name, bytes }, i) => {
    const first = chain(bytes.length / sector)
    bytes.copy(file, (1 + first) * sector)
    entry(i + 1, name, 2, free, i + 2 > streams.length ? free : i + 2, first, bytes.length)
  })
  for (let i = 0; i < tables * 128; i++) file.writeUInt32LE(links[i] ?? free, sector + 4 * i)
  return file
}
