import { pictureSize } from '@office/draw'

type Codes = ReadonlyMap<number, number>
interface Block { readonly dc: Codes; readonly ac: Codes }
interface Frame { readonly sampling: ReadonlyMap<number, number>; readonly units: number }

function frame(data: Uint8Array, width: number, height: number): Frame | undefined {
  if (data.length !== 15 || data[0] !== 8 || data[5] !== 3) return undefined
  const sampling = new Map<number, number>()
  let across = 1, down = 1, total = 0
  for (let at = 6; at < 15; at += 3) {
    const component = data[at], factor = data[at + 1] ?? 0, x = factor >> 4, y = factor & 15
    if (component === undefined || sampling.has(component) || x < 1 || y < 1 || x > 4 || y > 4 || (data[at + 2] ?? 4) > 3) return undefined
    across = Math.max(across, x)
    down = Math.max(down, y)
    total += x * y
    sampling.set(component, x * y)
  }
  if (total > 10) return undefined
  return { sampling, units: Math.ceil(width / (8 * across)) * Math.ceil(height / (8 * down)) }
}

function tables(data: Uint8Array, add: (id: number, codes: Codes) => void): boolean {
  let at = 0
  while (at < data.length) {
    const id = data[at++], start = at
    if (id === undefined || (id & 0xec) !== 0 || at + 16 > data.length) return false
    at += 16
    const codes = new Map<number, number>()
    let code = 1
    for (let level = 0; level < 16; level++) {
      code *= 2
      const count = data[start + level] ?? 0
      if (code + count >= 2 << (level + 1) || codes.size + count > 256) return false
      for (let i = 0; i < count; i++) {
        const symbol = data[at++]
        if (symbol === undefined) return false
        codes.set(code++, symbol)
      }
    }
    if (codes.size === 0) return false
    add(id, codes)
  }
  return true
}

function completeScan(bytes: Uint8Array, blocks: readonly Block[], units: number): boolean {
  let at = 0, left = 0, current = 0
  function bit(): number {
    if (left === 0) {
      const next = bytes[at++]
      if (next === undefined || (next === 255 && bytes[at++] !== 0)) return -1
      current = next
      left = 8
    }
    return (current >> --left) & 1
  }
  function symbol(codes: Codes): number {
    let code = 1
    for (let i = 0; i < 16; i++) {
      const b = bit()
      if (b < 0) return -1
      code = code * 2 + b
      const found = codes.get(code)
      if (found !== undefined) return found
    }
    return -1
  }
  const skip = (count: number): boolean => {
    for (let i = 0; i < count; i++) if (bit() < 0) return false
    return true
  }
  for (let unit = 0; unit < units; unit++) {
    for (const { dc, ac } of blocks) {
      const length = symbol(dc)
      if (length < 0 || length > 11 || !skip(length)) return false
      for (let i = 1; i < 64; i++) {
        const value = symbol(ac)
        if (value === 0) break
        const size = value & 15
        i += value >> 4
        if (value < 0 || i >= 64 || size > 10 || (size === 0 && value !== 240) || !skip(size)) return false
      }
    }
  }
  return at === bytes.length && (current & ((1 << left) - 1)) === (1 << left) - 1
}

export function jpegSize(bytes: Uint8Array) {
  if (bytes.length > 524288 || bytes.at(-2) !== 255 || bytes.at(-1) !== 217) return undefined
  const size = pictureSize(bytes)
  if (size?.type !== 'image/jpeg' || size.across * size.down > 16777216) return undefined
  const codes = new Map<number, Codes>(), quantizers = new Set<number>()
  let layout: Frame | undefined
  const required = new Set<number>()
  for (let at = 2; at + 4 <= bytes.length - 2;) {
    if (bytes[at] !== 255) return undefined
    const mark = bytes[at + 1], length = (bytes[at + 2] ?? 0) * 256 + (bytes[at + 3] ?? 0)
    if (length < 2 || at + 2 + length > bytes.length - 2) return undefined
    const data = bytes.subarray(at + 4, at + 2 + length)
    at += 2 + length
    if (mark === 224 || mark === 226) continue
    if (mark === 219) {
      if (data.length % 65 !== 0) return undefined
      for (let i = 0; i < data.length; i += 65) {
        const id = data[i] ?? 4
        if (id > 3 || data.subarray(i + 1, i + 65).includes(0)) return undefined
        quantizers.add(id)
      }
    } else if (mark === 196) {
      if (!tables(data, (id, values) => codes.set(id, values))) return undefined
    } else if (mark === 192 && layout === undefined) {
      layout = frame(data, size.across, size.down)
      if (layout === undefined) return undefined
      for (const i of [8, 11, 14]) required.add(data[i] ?? 4)
    } else if (mark === 218 && layout !== undefined) {
      if (data.length !== 10 || data[0] !== 3 || data[7] !== 0 || data[8] !== 63 || data[9] !== 0) return undefined
      for (const key of required) if (!quantizers.has(key)) return undefined
      const blocks: Block[] = [], seen = new Set<number>()
      for (let i = 1; i <= 5; i += 2) {
        const component = data[i] ?? -1, id = data[i + 1] ?? 255, count = layout.sampling.get(component)
        const dc = codes.get(id >> 4), ac = codes.get(16 + (id & 15))
        if (seen.has(component) || count === undefined || dc === undefined || ac === undefined) return undefined
        seen.add(component)
        for (let n = 0; n < count; n++) blocks.push({ dc, ac })
      }
      return completeScan(bytes.subarray(at, -2), blocks, layout.units) ? { width: size.across, height: size.down } : undefined
    } else return undefined
  }
  return undefined
}
