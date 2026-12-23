import { kinds, wideText, type OldRecord } from './ppt-records.ts'

export const ids = {
  turn: 0x004,
  textLeft: 0x081,
  textTop: 0x082,
  textRight: 0x083,
  textBottom: 0x084,
  wrap: 0x085,
  anchor: 0x087,
  textFit: 0x0bf,
  cropTop: 0x100,
  cropBottom: 0x101,
  cropLeft: 0x102,
  cropRight: 0x103,
  picture: 0x104,
  pictureName: 0x105,
  artText: 0x0c0,
  artSize: 0x0c3,
  geoLeft: 0x140,
  geoTop: 0x141,
  geoRight: 0x142,
  geoBottom: 0x143,
  points: 0x145,
  segments: 0x146,
  adjust: 0x147,
  adjustMore: 0x148,
  fillKind: 0x180,
  fillColour: 0x181,
  fillOpacity: 0x182,
  fillBack: 0x183,
  fillPicture: 0x186,
  fillAngle: 0x18b,
  fillFlags: 0x1bf,
  lineColour: 0x1c0,
  lineWidth: 0x1cb,
  dash: 0x1ce,
  startArrow: 0x1d0,
  endArrow: 0x1d1,
  lineFlags: 0x1ff,
  master: 0x301,
  name: 0x380,
  description: 0x381,
  shapeFlags: 0x3bf,
  shadowFlags: 0x23f,
  depthFlags: 0x2bf,
} as const
export interface OldProperties {
  readonly numbers: ReadonlyMap<number, number>
  readonly texts: ReadonlyMap<number, string>
  readonly lists: ReadonlyMap<number, DataView>
}
const wordy: ReadonlySet<number> = new Set([ids.name, ids.description, ids.artText, ids.pictureName])
export const each = (data: DataView, at: number): number => {
  const size = data.getUint16(at + 4, true)
  return size === 0xfff0 ? 4 : size
}
const listSize = (data: DataView, at: number): number => data.getUint16(at, true) * each(data, at)
export function propertiesOf(records: readonly OldRecord[]): OldProperties {
  const numbers = new Map<number, number>(),
    texts = new Map<number, string>(),
    lists = new Map<number, DataView>()
  for (const { type, instance, data } of records) {
    if (type !== kinds.properties && type !== kinds.moreProperties) continue
    let after = instance * 6
    for (let i = 0; i < instance && i * 6 + 6 <= data.byteLength; i++) {
      const code = data.getUint16(i * 6, true),
        value = data.getUint32(i * 6 + 2, true),
        id = code & 0x3fff
      numbers.set(id, value)
      if ((code & 0x8000) === 0) continue
      const isList = id === ids.points || id === ids.segments,
        counted = isList && after + 6 <= data.byteLength ? 6 + listSize(data, after) : value,
        end = Math.min(data.byteLength, after + counted)
      if (isList) lists.set(id, new DataView(data.buffer, data.byteOffset + after, end - after))
      if (wordy.has(id)) texts.set(id, wideText(data, after, end).replace(/\0[^]*$/, ''))
      after = end
    }
  }
  return { numbers, texts, lists }
}
export function flagIn(all: readonly OldProperties[], id: number, bit: number): boolean | undefined {
  for (const { numbers } of all) {
    const value = numbers.get(id)
    if (value !== undefined && (value & (bit << 16)) !== 0) return (value & bit) !== 0
  }
  return undefined
}
export function numberIn(all: readonly OldProperties[], id: number): number | undefined {
  for (const { numbers } of all) {
    const value = numbers.get(id)
    if (value !== undefined) return value
  }
  return undefined
}
