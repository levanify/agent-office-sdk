import { Cursor, type OldRecord } from './ppt-records.ts'

export type OldColour =
  { readonly kind: 'rgb'; readonly hex: string } | { readonly kind: 'scheme'; readonly index: number }
export interface OldParagraphLook {
  readonly bullet?: boolean | undefined
  readonly bulletSign?: string | undefined
  readonly bulletFont?: number | undefined
  readonly bulletSize?: number | undefined
  readonly bulletColour?: OldColour | undefined
  readonly align?: number | undefined
  readonly line?: number | undefined
  readonly before?: number | undefined
  readonly after?: number | undefined
  readonly margin?: number | undefined
  readonly indent?: number | undefined
  readonly rightToLeft?: boolean | undefined
}
export interface OldLetterLook {
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  readonly underline?: boolean | undefined
  readonly font?: number | undefined
  readonly size?: number | undefined
  readonly colour?: OldColour | undefined
  readonly raised?: number | undefined
}
export interface OldLevel {
  readonly paragraph: OldParagraphLook
  readonly letters: OldLetterLook
}
export const hexOf = (red: number, green: number, blue: number): string =>
  [red, green, blue].map((n) => n.toString(16).padStart(2, '0').toUpperCase()).join('')
function colourAt(cursor: Cursor): OldColour | undefined {
  const [red, green, blue, index] = [cursor.byte(), cursor.byte(), cursor.byte(), cursor.byte()]
  if (index < 8) return { kind: 'scheme', index }
  return index === 0xfe ? { kind: 'rgb', hex: hexOf(red, green, blue) } : undefined
}
const when = <T>(mask: number, bit: number, read: () => T): T | undefined => ((mask & bit) === 0 ? undefined : read())
export const paragraphOver = (base: OldParagraphLook, own: OldParagraphLook): OldParagraphLook => ({
  bullet: own.bullet ?? base.bullet,
  bulletSign: own.bulletSign ?? base.bulletSign,
  bulletFont: own.bulletFont ?? base.bulletFont,
  bulletSize: own.bulletSize ?? base.bulletSize,
  bulletColour: own.bulletColour ?? base.bulletColour,
  align: own.align ?? base.align,
  line: own.line ?? base.line,
  before: own.before ?? base.before,
  after: own.after ?? base.after,
  margin: own.margin ?? base.margin,
  indent: own.indent ?? base.indent,
  rightToLeft: own.rightToLeft ?? base.rightToLeft,
})
export const lettersOver = (base: OldLetterLook, own: OldLetterLook): OldLetterLook => ({
  bold: own.bold ?? base.bold,
  italic: own.italic ?? base.italic,
  underline: own.underline ?? base.underline,
  font: own.font ?? base.font,
  size: own.size ?? base.size,
  colour: own.colour ?? base.colour,
  raised: own.raised ?? base.raised,
})

export function paragraphLook(cursor: Cursor): OldParagraphLook {
  const mask = cursor.long(),
    flags = when(mask, 0xf, cursor.short),
    sign = when(mask, 0x80, cursor.short),
    font = when(mask, 0x10, cursor.short),
    size = when(mask, 0x40, cursor.signed),
    colour = when(mask, 0x20, () => colourAt(cursor)),
    align = when(mask, 0x800, cursor.short),
    line = when(mask, 0x1000, cursor.signed),
    before = when(mask, 0x2000, cursor.signed),
    after = when(mask, 0x4000, cursor.signed),
    margin = when(mask, 0x100, cursor.signed),
    indent = when(mask, 0x400, cursor.signed)
  when(mask, 0x8000, cursor.short)
  when(mask, 0x100000, () => {
    cursor.skip(cursor.short() * 4)
  })
  when(mask, 0x10000, cursor.short)
  when(mask, 0xe0000, cursor.short)
  const direction = when(mask, 0x200000, cursor.short)
  const own = (bit: number): boolean | undefined =>
    (mask & bit) === 0 || flags === undefined ? undefined : (flags & bit) !== 0
  return {
    bullet: own(1),
    bulletSign: sign === undefined || sign === 0 ? undefined : String.fromCharCode(sign),
    bulletFont: own(2) === false ? undefined : font,
    bulletSize: own(8) === false ? undefined : size,
    bulletColour: own(4) === false ? undefined : colour,
    align,
    line,
    before,
    after,
    margin,
    indent,
    rightToLeft: direction === undefined ? undefined : direction === 1,
  }
}
export function letterLook(cursor: Cursor): OldLetterLook {
  const mask = cursor.long(),
    style = when(mask, 0xffff, cursor.short),
    font = when(mask, 0x10000, cursor.short)
  when(mask, 0x200000, cursor.short)
  when(mask, 0x400000, cursor.short)
  when(mask, 0x800000, cursor.short)
  const size = when(mask, 0x20000, cursor.short),
    colour = when(mask, 0x40000, () => colourAt(cursor)),
    raised = when(mask, 0x80000, cursor.signed)
  const own = (bit: number): boolean | undefined =>
    (mask & bit) === 0 || style === undefined ? undefined : (style & bit) !== 0
  return { bold: own(1), italic: own(2), underline: own(4), font, size, colour, raised }
}
export function masterLevels(record: OldRecord): readonly OldLevel[] {
  const cursor = new Cursor(record.data),
    count = Math.min(5, cursor.short()),
    levels: OldLevel[] = []
  for (let i = 0; i < count; i++) {
    if (record.instance >= 5) cursor.short()
    const paragraph = paragraphLook(cursor),
      before = levels.at(-1)
    levels.push({
      paragraph: paragraphOver(before?.paragraph ?? {}, paragraph),
      letters: lettersOver(before?.letters ?? {}, letterLook(cursor)),
    })
  }
  return levels
}
