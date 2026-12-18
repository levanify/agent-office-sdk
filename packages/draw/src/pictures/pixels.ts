export interface Pixels { readonly width: number; readonly height: number; readonly data: Uint8ClampedArray<ArrayBuffer> }
export const mostPixels = 64_000_000
export const blankPixels = (width: number, height: number): Pixels => ({ width, height, data: new Uint8ClampedArray(width * height * 4) })
export const fits = (width: number, height: number): boolean => width > 0 && height > 0 && width * height <= mostPixels
export function turnedPixels(pixels: Pixels, turn: number): Pixels {
  if (turn < 2 || turn > 8) return pixels
  const { width, height } = pixels, across = turn > 4 ? height : width, down = turn > 4 ? width : height, out = blankPixels(across, down), from = new Uint32Array(pixels.data.buffer), to = new Uint32Array(out.data.buffer)
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) {
    const right = width - 1 - x, below = height - 1 - y, [toX, toY] = turn === 2 ? [right, y] : turn === 3 ? [right, below] : turn === 4 ? [x, below] : turn === 5 ? [y, x] : turn === 6 ? [below, x] : turn === 7 ? [below, right] : [y, right]
    to[toY * across + toX] = from[y * width + x] ?? 0
  }
  return out
}
export function repeatedPixels({ data, width, height }: Pixels, times: number): Pixels {
  const out = blankPixels(width * times, height * times), row = width * 4
  for (let y = 0; y < height; y++) for (let i = 0; i < times; i++) out.data.set(data.subarray(y * row, (y + 1) * row), (y * times * width + i * width) * 4)
  for (let i = 1; i < times; i++) out.data.copyWithin(i * height * times * row, 0, height * times * row)
  return out
}
export function mirroredPixels(pixels: Pixels, flip: 'x' | 'y' | 'xy'): Pixels {
  const { width, height } = pixels, out = repeatedPixels(pixels, 2), across = width * 2, dots = new Uint32Array(out.data.buffer), right = flip !== 'y', down = flip !== 'x'
  if (right) for (let y = 0; y < height * 2; y++) for (let x = 0; x < width; x++) dots[y * across + across - 1 - x] = dots[y * across + x] ?? 0
  if (down) for (let y = 0; y < height; y++) dots.copyWithin((height * 2 - 1 - y) * across, y * across, (y + 1) * across)
  return out
}
