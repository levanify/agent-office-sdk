import type { Result } from 'effect'
import { attempt } from '../xml/attempt.ts'
import { NotAnOfficeFile, notOffice } from '../xml/damage.ts'

const endOfChain = 0xfffffffe,
  unused = 0xffffffff,
  smallest = 4096,
  smallSector = 64,
  sectorSize = 512,
  entrySize = 128,
  mostBytes = 512 * 1024 * 1024,
  longestPath = 1_024
const kinds = { folder: 1, stream: 2, root: 5 } as const
const magic: readonly number[] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]

export const isCompound = (bytes: Uint8Array): boolean => magic.every((byte, i) => bytes[i] === byte)
function damaged(why: string): never {
  notOffice(`This file is damaged. ${why}`)
}

interface Sectors {
  readonly count: number
  readonly size: number
  readonly claim: (sector: number) => void
  readonly at: (sector: number) => Uint8Array
}
function claims(count: number): Sectors['claim'] {
  const used = new Set<number>()
  return (sector) => {
    if (sector >= count || used.has(sector)) damaged('A part of it is missing or used twice')
    used.add(sector)
  }
}
function follow(first: number, links: readonly number[], sectors: Sectors, length?: number): Uint8Array {
  const found: number[] = []
  for (let sector = first; sector !== endOfChain; sector = links[sector] ?? damaged('A part of it is missing')) {
    sectors.claim(sector)
    found.push(sector)
  }
  if (length !== undefined && found.length < Math.ceil(length / sectors.size)) damaged('A part has the wrong size')
  const out = new Uint8Array(found.length * sectors.size)
  for (const [i, sector] of found.entries()) out.set(sectors.at(sector), i * sectors.size)
  return length === undefined ? out : out.subarray(0, length)
}
function wholeSector(bytes: Uint8Array, size: number): Uint8Array {
  if (bytes.length === size) return bytes
  const out = new Uint8Array(size)
  out.set(bytes)
  return out
}
const numbersIn = (bytes: Uint8Array): readonly number[] => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  return Array.from({ length: Math.floor(bytes.length / 4) }, (_, i) => view.getUint32(i * 4, true))
}

export const compoundFrom = (bytes: Uint8Array): Result.Result<ReadonlyMap<string, Uint8Array>, NotAnOfficeFile> =>
  attempt(() => readCompound(bytes), NotAnOfficeFile)
export function readCompound(bytes: Uint8Array): ReadonlyMap<string, Uint8Array> {
  if (!isCompound(bytes) || bytes.length < sectorSize) damaged('It does not begin as an Office container')
  if (bytes.length > mostBytes) notOffice('This file is too large to open')
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength),
    long = (at: number): number => view.getUint32(at, true),
    size = 1 << view.getUint16(30, true)
  if ((size !== 512 && size !== 4096) || view.getUint16(32, true) !== 6 || long(56) !== smallest)
    damaged('Its container has an unknown layout')
  const count = Math.ceil(bytes.length / size) - 1,
    sectors: Sectors = {
      count,
      size,
      claim: claims(count),
      at: (n) => wholeSector(bytes.subarray((n + 1) * size, (n + 2) * size), size),
    },
    tables: number[] = [],
    wanted = long(44)
  if (wanted === 0 || wanted > count) damaged('Its container has an impossible size')
  const take = (all: readonly number[]): void => {
    for (const sector of all) if (tables.length < wanted) tables.push(sector)
  }
  take(numbersIn(bytes.subarray(76, sectorSize)))
  let next = long(68)
  for (let i = 0; i < long(72) && tables.length < wanted; i++) {
    if (next >= count) damaged('A part of its container is missing')
    const all = numbersIn(sectors.at(next))
    take(all.slice(0, -1))
    next = all.at(-1) ?? endOfChain
  }
  if (tables.length !== wanted || new Set(tables).size !== wanted || tables.some((sector) => sector >= count))
    damaged('A part of its container is missing or used twice')
  const links = tables.flatMap((sector) => numbersIn(sectors.at(sector))),
    directory = follow(long(48), links, sectors),
    entries = new DataView(directory.buffer, directory.byteOffset, directory.byteLength),
    found = new Map<string, Uint8Array>(),
    seen = new Set<number>()
  if (directory[66] !== kinds.root) damaged('Its container has no beginning')
  const small = follow(entries.getUint32(116, true), links, sectors),
    smallLinks = long(64) === 0 ? [] : numbersIn(follow(long(60), links, sectors)),
    smallCount = Math.floor(small.length / smallSector),
    smallSectors: Sectors = {
      count: smallCount,
      size: smallSector,
      claim: claims(smallCount),
      at: (n) => small.subarray(n * smallSector, (n + 1) * smallSector),
    }
  const waiting: { readonly entry: number; readonly folder: string }[] = [
    { entry: entries.getUint32(76, true), folder: '' },
  ]
  for (let one = waiting.pop(); one !== undefined; one = waiting.pop()) {
    const { entry, folder } = one,
      at = entry * entrySize
    if (entry === unused) continue
    if (seen.has(entry) || at + entrySize > directory.length) damaged('Its list of parts is broken')
    seen.add(entry)
    const nameSize = entries.getUint16(at + 64, true)
    if (nameSize < 4 || nameSize > 64 || nameSize % 2 !== 0) damaged('Its list of parts is broken')
    const kind = directory[at + 66],
      path =
        folder +
        Array.from({ length: nameSize / 2 - 1 }, (_, i) =>
          String.fromCharCode(entries.getUint16(at + i * 2, true)),
        ).join('')
    if (path.length > longestPath) damaged('Its folders are nested too deeply')
    if (found.has(path)) damaged('Its list of parts is broken')
    waiting.push(
      { entry: entries.getUint32(at + 68, true), folder },
      { entry: entries.getUint32(at + 72, true), folder },
    )
    if (kind === kinds.folder) waiting.push({ entry: entries.getUint32(at + 76, true), folder: path + '/' })
    if (kind !== kinds.stream) continue
    const first = entries.getUint32(at + 116, true),
      length = entries.getUint32(at + 120, true)
    if (length > bytes.length || (size === 4096 && entries.getUint32(at + 124, true) !== 0))
      damaged('A part has the wrong size')
    found.set(
      path,
      length === 0
        ? new Uint8Array()
        : length < smallest
          ? follow(first, smallLinks, smallSectors, length)
          : follow(first, links, sectors, length),
    )
  }
  return found
}
