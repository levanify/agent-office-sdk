import { inflateSync } from 'node:zlib'

const channels: ReadonlyMap<number, number> = new Map([
  [2, 3],
  [6, 4],
])
export interface PngDots {
  readonly width: number
  readonly height: number
  readonly at: (x: number, y: number) => readonly number[]
}
function nearest(left: number, up: number, corner: number): number {
  const guess = left + up - corner,
    [a, b, c] = [Math.abs(guess - left), Math.abs(guess - up), Math.abs(guess - corner)]
  return a <= b && a <= c ? left : b <= c ? up : corner
}
export function pngDots(bytes: Uint8Array): PngDots {
  const file = Buffer.from(bytes),
    parts: Buffer[] = []
  for (let at = 8; at < file.length; at += file.readUInt32BE(at) + 12)
    if (file.toString('latin1', at + 4, at + 8) === 'IDAT')
      parts.push(file.subarray(at + 8, at + 8 + file.readUInt32BE(at)))
  const [width, height] = [file.readUInt32BE(16), file.readUInt32BE(20)],
    each = channels.get(file.readUInt8(25))
  if (file.readUInt8(24) !== 8 || file.readUInt8(28) !== 0 || each === undefined) throw new Error('Another kind of PNG')
  const packed = inflateSync(Buffer.concat(parts)),
    across = width * each,
    dots = new Uint8Array(across * height)
  for (let y = 0; y < height; y++) {
    const filter = packed.readUInt8(y * (across + 1))
    for (let x = 0; x < across; x++) {
      const spot = y * across + x,
        left = x < each ? 0 : (dots[spot - each] ?? 0),
        up = y === 0 ? 0 : (dots[spot - across] ?? 0),
        corner = x < each || y === 0 ? 0 : (dots[spot - across - each] ?? 0)
      const added = [0, left, up, Math.floor((left + up) / 2), nearest(left, up, corner)][filter] ?? 0
      dots[spot] = packed.readUInt8(y * (across + 1) + 1 + x) + added
    }
  }
  return {
    width,
    height,
    at: (x, y) => {
      const from = (Math.floor(y * height) * width + Math.floor(x * width)) * each
      return [...dots.subarray(from, from + 3)]
    },
  }
}
