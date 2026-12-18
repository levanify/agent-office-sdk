import type { Recolouring } from '../model/drawing.ts'

type Data = Uint8ClampedArray
type Triple = readonly [number, number, number]
const closeBy = 9
const near = (n: number): number => Math.min(1, Math.max(0, n))
export const recolourKey = (changes: readonly Recolouring[]): string => changes.map((c) => Object.values(c).join(',')).join('|')

function partsOf(colour: string): Triple {
  const n = Number.parseInt(colour.replace('#', ''), 16)
  return Number.isNaN(n) ? [0, 0, 0] : [n >> 16 & 255, n >> 8 & 255, n & 255]
}
const greyOf = (data: Data, i: number): number => (data[i] ?? 0) * 0.2126 + (data[i + 1] ?? 0) * 0.7152 + (data[i + 2] ?? 0) * 0.0722
function put(data: Data, i: number, [r, g, b]: Triple): void { data[i] = r; data[i + 1] = g; data[i + 2] = b }
function eachLevel(data: Data, change: (level: number) => number): void {
  const levels = Uint8ClampedArray.from({ length: 256 }, (_, level) => change(level))
  for (let i = 0; i < data.length; i += 4) for (let c = i; c < i + 3; c++) data[c] = levels[data[c] ?? 0] ?? 0
}
function eachColour(data: Data, change: (rgb: Triple) => Triple): void {
  let before = -1, made: Triple = [0, 0, 0]
  for (let i = 0; i < data.length; i += 4) {
    const r = data[i] ?? 0, g = data[i + 1] ?? 0, b = data[i + 2] ?? 0, now = r << 16 | g << 8 | b
    if (now !== before) { made = change([r, g, b]); before = now }
    put(data, i, made)
  }
}
function fromHsl(hue: number, full: number, light: number): Triple {
  const span = (1 - Math.abs(2 * light - 1)) * full, at = (n: number): number => { const k = (n + hue / 30) % 12; return (light - span / 2 * Math.max(-1, Math.min(k - 3, 9 - k, 1))) * 255 }
  return [at(0), at(8), at(4)]
}
function toHsl([red, green, blue]: Triple): Triple {
  const r = red / 255, g = green / 255, b = blue / 255, most = Math.max(r, g, b), least = Math.min(r, g, b), light = (most + least) / 2, span = most - least
  if (span === 0) return [0, 0, light]
  return [(most === r ? ((g - b) / span + 6) % 6 : most === g ? (b - r) / span + 2 : (r - g) / span + 4) * 60, span / (1 - Math.abs(2 * light - 1)), light]
}
function change(data: Data, by: Recolouring): void {
  switch (by.kind) {
    case 'grey':
      for (let i = 0; i < data.length; i += 4) { const grey = greyOf(data, i); put(data, i, [grey, grey, grey]) }
      return
    case 'black_and_white':
      for (let i = 0; i < data.length; i += 4) { const level = greyOf(data, i) >= by.from * 255 ? 255 : 0; put(data, i, [level, level, level]) }
      return
    case 'two_tones': {
      const dark = partsOf(by.dark), light = partsOf(by.light)
      for (let i = 0; i < data.length; i += 4) { const share = greyOf(data, i) / 255; put(data, i, [dark[0] + (light[0] - dark[0]) * share, dark[1] + (light[1] - dark[1]) * share, dark[2] + (light[2] - dark[2]) * share]) }
      return
    }
    case 'light': {
      const times = by.contrast >= 0 ? 1 / Math.max(0.004, 1 - by.contrast) : 1 + by.contrast
      eachLevel(data, (level) => ((level / 255 + by.bright / 2 - 0.5) * times + 0.5 + by.bright / 2) * 255)
      return
    }
    case 'gain': eachLevel(data, (level) => ((level / 255 - 0.5) * by.times + 0.5 + by.plus) * 255); return
    case 'replaced': {
      const [r, g, b] = partsOf(by.colour), to = partsOf(by.to)
      for (let i = 0; i < data.length; i += 4) {
        if (Math.abs((data[i] ?? 0) - r) > closeBy || Math.abs((data[i + 1] ?? 0) - g) > closeBy || Math.abs((data[i + 2] ?? 0) - b) > closeBy) continue
        put(data, i, to)
        data[i + 3] = (data[i + 3] ?? 0) * by.opacity
      }
      return
    }
    case 'one_colour': { const to = partsOf(by.colour); for (let i = 0; i < data.length; i += 4) put(data, i, to); return }
    case 'tinted': {
      const colour = fromHsl(by.hue, 1, 0.5), share = near(Math.abs(by.share))
      eachColour(data, (rgb) => { const light = toHsl(rgb)[2], [r, g, b] = light <= 0.5 ? [colour[0] * light * 2, colour[1] * light * 2, colour[2] * light * 2] : [255 - (255 - colour[0]) * (1 - light) * 2, 255 - (255 - colour[1]) * (1 - light) * 2, 255 - (255 - colour[2]) * (1 - light) * 2]; return [rgb[0] + (r - rgb[0]) * share, rgb[1] + (g - rgb[1]) * share, rgb[2] + (b - rgb[2]) * share] })
      return
    }
    case 'shifted': eachColour(data, (rgb) => { const [hue, full, light] = toHsl(rgb); return fromHsl(((hue + by.hue) % 360 + 360) % 360, near(full + by.full), near(light + by.light)) })
  }
}
export function recolour(data: Data, changes: readonly Recolouring[]): void { for (const one of changes) change(data, one) }
export function recolouredInk(changes: readonly Recolouring[]): (colour: string, opacity?: number) => { readonly colour: string; readonly opacity: number } {
  const known = new Map<string, { readonly colour: string; readonly share: number }>()
  const changed = (colour: string): { readonly colour: string; readonly share: number } => {
    const data = new Uint8ClampedArray([...partsOf(colour), 255])
    recolour(data, changes)
    return { colour: `#${Array.from(data.subarray(0, 3), (n) => n.toString(16).padStart(2, '0')).join('').toUpperCase()}`, share: (data[3] ?? 255) / 255 }
  }
  return (colour, opacity = 1) => {
    const made = known.get(colour) ?? changed(colour)
    known.set(colour, made)
    return { colour: made.colour, opacity: opacity * made.share }
  }
}
