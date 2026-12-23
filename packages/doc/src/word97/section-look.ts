import { element, type Element } from '@office/ooxml'
import type { Setting, Settings } from './changes.ts'
import { numberFormats, section as codes, sectionBorders, sectionStarts, verticals } from './codes.data.ts'
import type { OldFile } from './file-head.ts'
import { borderAt } from './lines-and-colours.ts'
import { plexIn } from './stream.ts'
import { put, setting } from '../model/tree.ts'

export interface OldSection {
  readonly to: number
  readonly settings: Settings
}
export function sectionsIn(file: OldFile): readonly OldSection[] {
  const plex = plexIn(file.table('sections'), 12),
    known = new Map<number, Settings>()
  const settingsAt = (at: number): Settings => {
    const size = file.main.holds(at, 2) ? file.main.word(at) : 0,
      found =
        known.get(at) ??
        (file.main.holds(at + 2, size) && size > 0 ? file.room.settings(file.main.part(at + 2, size)) : [])
    known.set(at, found)
    return found
  }
  return Array.from({ length: plex.count }, (_, i) => ({
    to: plex.at[i + 1] ?? 0,
    settings: settingsAt(plex.data(i).long(2)),
  }))
}
const formats: ReadonlyMap<number, string> = new Map(numberFormats)
export function sectionProperties(settings: Settings, references: readonly Element[]): Element {
  const said = (code: number): Setting['value'] | undefined => settings.findLast((one) => one.code === code)?.value,
    word = (code: number): number | undefined => said(code)?.word(0),
    short = (code: number): number | undefined => said(code)?.short(0),
    byte = (code: number): number | undefined => said(code)?.byte(0),
    on = (code: number): boolean => (byte(code) ?? 0) !== 0
  let out = element('w:sectPr', {}, references)
  const start = sectionStarts[byte(codes.starts) ?? 2]
  if (start !== undefined && start !== 'nextPage') out = put(out, setting('w:type', start))
  out = put(
    out,
    element('w:pgSz', {
      'w:w': word(codes.width) ?? 12240,
      'w:h': word(codes.height) ?? 15840,
      'w:orient': byte(codes.landscape) === 2 ? 'landscape' : undefined,
    }),
  )
  out = put(
    out,
    element('w:pgMar', {
      'w:top': short(codes.top) ?? 1440,
      'w:right': word(codes.right) ?? 1800,
      'w:bottom': short(codes.bottom) ?? 1440,
      'w:left': word(codes.left) ?? 1800,
      'w:header': word(codes.header) ?? 720,
      'w:footer': word(codes.footer) ?? 720,
      'w:gutter': word(codes.gutter) ?? 0,
    }),
  )
  const lines = sectionBorders.flatMap(([name, old, now]) => {
    const value = said(now) ?? said(old),
      line = value === undefined ? undefined : borderAt(name, value)
    return line === undefined || line.attributes['w:val'] === 'nil' ? [] : [line]
  })
  if (lines.length > 0) out = put(out, element('w:pgBorders', {}, lines))
  const every = word(codes.lineEvery) ?? 0
  if (every > 0)
    out = put(
      out,
      element('w:lnNumType', {
        'w:countBy': every,
        'w:start': word(codes.lineFirst) ?? 0,
        'w:distance': word(codes.lineGap) ?? 0,
        'w:restart': ['newPage', 'newSection', 'continuous'][byte(codes.lineRestart) ?? 0],
      }),
    )
  const format = formats.get(byte(codes.numbers) ?? 0),
    first = on(codes.restart) ? (said(codes.newFirst)?.long(0) ?? word(codes.first) ?? 1) : undefined
  if (first !== undefined || (format !== undefined && format !== 'decimal'))
    out = put(out, element('w:pgNumType', { 'w:fmt': format === 'decimal' ? undefined : format, 'w:start': first }))
  const columns = Math.min(45, (word(codes.columns) ?? 0) + 1)
  if (columns > 1) {
    const even = byte(codes.evenColumns) !== 0,
      each = (code: number, index: number): number | undefined =>
        settings.findLast((one) => one.code === code && one.value.byte(0) === index)?.value.word(1)
    out = put(
      out,
      element(
        'w:cols',
        {
          'w:num': columns,
          'w:space': word(codes.columnGap) ?? 720,
          'w:sep': on(codes.lineBetween) ? '1' : undefined,
          'w:equalWidth': even ? undefined : '0',
        },
        even
          ? []
          : Array.from({ length: columns }, (_, i) =>
              element('w:col', { 'w:w': each(codes.columnWidth, i) ?? 720, 'w:space': each(codes.columnSpace, i) }),
            ),
      ),
    )
  }
  const vertical = verticals[byte(codes.vertical) ?? 0]
  if (vertical !== undefined && vertical !== 'top') out = put(out, setting('w:vAlign', vertical))
  if (on(codes.title)) out = put(out, element('w:titlePg'))
  if (on(codes.rightToLeft)) out = put(out, element('w:bidi'))
  return out
}
