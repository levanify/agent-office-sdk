import type { Stream } from './stream.ts'

export interface DrawnRecord {
  readonly kind: number
  readonly extra: number
  readonly isFolder: boolean
  readonly body: Stream
  readonly end: number
}
export const drawnKinds = {
  groupFolder: 0xf003,
  shapeFolder: 0xf004,
  store: 0xf001,
  stored: 0xf007,
  groupFrame: 0xf009,
  shape: 0xf00a,
  settings: 0xf00b,
  moreSettings: 0xf122,
  words: 0xf00d,
  inGroup: 0xf00f,
} as const
const mostRecords = 100_000
export function recordAt(part: Stream, at: number): DrawnRecord | undefined {
  if (!part.holds(at, 8)) return undefined
  const first = part.word(at),
    length = part.long(at + 4)
  return part.holds(at + 8, length)
    ? {
        kind: part.word(at + 2),
        extra: first >> 4,
        isFolder: (first & 15) === 15,
        body: part.part(at + 8, length),
        end: at + 8 + length,
      }
    : undefined
}
export function recordsIn(part: Stream): readonly DrawnRecord[] {
  const out: DrawnRecord[] = []
  for (let next = recordAt(part, 0); next !== undefined && out.length < mostRecords; next = recordAt(part, next.end))
    out.push(next)
  return out
}
export interface Said {
  readonly value: number
  readonly more: Stream | undefined
}
export type DrawnSettings = ReadonlyMap<number, Said>
export function drawnSettings(records: readonly DrawnRecord[]): DrawnSettings {
  const out = new Map<number, Said>()
  for (const { kind, extra, body } of records) {
    if (kind !== drawnKinds.settings && kind !== drawnKinds.moreSettings) continue
    let more = 6 * extra
    for (let i = 0; i < extra && body.holds(6 * i, 6); i++) {
      const about = body.word(6 * i),
        value = body.long(6 * i + 2),
        isLong = (about & 0x8000) !== 0
      out.set(about & 0x3fff, { value, more: isLong && body.holds(more, value) ? body.part(more, value) : undefined })
      if (isLong) more += value
    }
  }
  return out
}
const textOf = (said: Said | undefined): string => {
  const more = said?.more
  return more === undefined ? '' : (more.text(0, Math.floor(more.length / 2)).split('\0')[0] ?? '')
}
export const drawnText = (settings: DrawnSettings, code: number): string => textOf(settings.get(code))
