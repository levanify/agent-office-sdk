import { element, type Element } from '@office/ooxml'
import { borderNames, palette, shadeNames } from './codes.data.ts'
import type { Stream } from './stream.ts'

const hex = (n: number): string => n.toString(16).padStart(2, '0').toUpperCase()
export const colourAt = (value: Stream, at: number): string =>
  value.byte(at + 3) !== 0 ? 'auto' : `${hex(value.byte(at))}${hex(value.byte(at + 1))}${hex(value.byte(at + 2))}`
export const oldColour = (index: number): string => palette[index]?.[0] ?? 'auto'

export function borderAt(name: string, value: Stream, at = 0): Element | undefined {
  const isNew = value.length - at >= 8,
    from = isNew ? at + 4 : at
  if (!value.holds(from, 4)) return undefined
  const width = value.byte(from),
    kind = value.byte(from + 1)
  if (kind === 0xff || (!isNew && value.long(from) === 0xffffffff)) return undefined
  const about = value.byte(from + (isNew ? 2 : 3)),
    style = borderNames[kind] ?? 'single'
  if (kind === 0) return element(name, { 'w:val': 'nil' })
  return element(name, {
    'w:val': style,
    'w:sz': Math.max(2, width),
    'w:space': about & 0x1f,
    'w:color': isNew ? colourAt(value, at) : oldColour(value.byte(from + 2)),
    'w:shadow': (about & 0x20) === 0 ? undefined : '1',
    'w:frame': (about & 0x40) === 0 ? undefined : '1',
  })
}
export function oldBorderAt(name: string, value: Stream, at: number): Element | undefined {
  return value.holds(at, 4) ? borderAt(name, value.part(at, 4)) : undefined
}
export const shadeAt = (value: Stream, at = 0): Element | undefined =>
  value.holds(at, 10) && value.word(at + 8) !== 0xffff
    ? element('w:shd', {
        'w:val': shadeNames[value.word(at + 8)] ?? 'clear',
        'w:color': colourAt(value, at),
        'w:fill': colourAt(value, at + 4),
      })
    : undefined
export function oldShadeAt(value: Stream, at = 0): Element | undefined {
  if (!value.holds(at, 2)) return undefined
  const all = value.word(at)
  return all === 0xffff
    ? undefined
    : element('w:shd', {
        'w:val': shadeNames[all >> 10] ?? 'clear',
        'w:color': oldColour(all & 0x1f),
        'w:fill': oldColour((all >> 5) & 0x1f),
      })
}
