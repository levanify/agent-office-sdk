import { element, type Element } from '@office/ooxml'
import { setting } from '../model/tree.ts'
import { settingsIn, type Settings } from './changes.ts'
import type { OldFile } from './file-head.ts'
import { paragraphProperties } from './paragraph-look.ts'
import { runProperties, type Names } from './run-look.ts'
import { Stream } from './stream.ts'

export interface OldStyle {
  readonly number: number
  readonly kind: 'paragraph' | 'character' | 'table' | 'numbering'
  readonly name: string
  readonly base: number | undefined
  readonly next: number | undefined
  readonly paragraph: Settings
  readonly run: Settings
  readonly hidden: boolean
}
const kinds = ['paragraph', 'paragraph', 'character', 'table', 'numbering'] as const,
  noStyle = 0xfff,
  mostStyles = 4096
function styleIn(part: Stream, number: number, head: number): OldStyle | undefined {
  if (part.length < head + 2) return undefined
  const about = part.word(2),
    counts = part.word(4),
    kind = kinds[about & 0xf],
    letters = part.word(head)
  if (kind === undefined || !part.holds(head + 2, 2 * letters + 2)) return undefined
  let at = head + 4 + 2 * letters
  const parts: Stream[] = []
  for (let i = 0; i < (counts & 0xf) && part.holds(at, 2); i++) {
    const size = part.word(at)
    if (!part.holds(at + 2, size)) break
    parts.push(part.part(at + 2, size))
    at += 2 + size + (size % 2)
  }
  const read = (one: Stream | undefined, from = 0): Settings =>
      one === undefined || one.length < from ? [] : [...settingsIn(one.part(from, one.length - from))],
    [first, second] = kind === 'table' ? [parts[1], parts[2]] : parts,
    base = about >> 4,
    next = counts >> 4
  return {
    number,
    kind,
    name:
      part
        .text(head + 2, letters)
        .split(',')[0]
        ?.trim() ?? '',
    base: base === noStyle || base === number ? undefined : base,
    next: next === noStyle || next === number ? undefined : next,
    paragraph: kind === 'character' ? [] : read(first, 2),
    run: kind === 'character' ? read(first) : kind === 'numbering' ? [] : read(second),
    hidden: (part.word(8) & 2) !== 0,
  }
}
export interface StyleSheet {
  readonly styles: ReadonlyMap<number, OldStyle>
  readonly fonts: readonly number[]
}
export function styleSheetIn(file: OldFile): StyleSheet {
  const part = file.table('styles'),
    styles = new Map<number, OldStyle>()
  if (part.length < 20) return { styles, fonts: [] }
  const size = part.word(0),
    count = Math.min(mostStyles, part.word(2)),
    head = Math.max(10, part.word(4))
  let at = 2 + size
  for (let i = 0; i < count && part.holds(at, 2); i++) {
    const length = part.word(at)
    if (!part.holds(at + 2, length)) break
    const style = length === 0 ? undefined : styleIn(part.part(at + 2, length), i, head)
    if (style !== undefined && style.name !== '') styles.set(i, style)
    at += 2 + length + (length % 2)
  }
  return {
    styles,
    fonts: [14, 16, 18].flatMap((from) => (part.holds(from, 2) && size >= from ? [part.word(from)] : [])),
  }
}
const plainId = (name: string): string => name.replaceAll(/[^A-Za-z0-9]/g, '')
export function styleIds(styles: ReadonlyMap<number, OldStyle>): ReadonlyMap<number, string> {
  const out = new Map<number, string>(),
    taken = new Set<string>()
  for (const [number, { name }] of styles) {
    const wanted = plainId(name) === '' ? `Style${number}` : plainId(name).slice(0, 60),
      id = taken.has(wanted.toLowerCase()) ? `${wanted}${number}x` : wanted
    taken.add(id.toLowerCase())
    out.set(number, id)
  }
  return out
}
const deepest = 12
export function toggledIn(styles: ReadonlyMap<number, OldStyle>, from: number | undefined, code: number): boolean {
  let at = from
  let turns = 0
  for (let i = 0; i < deepest && at !== undefined; i++) {
    const style: OldStyle | undefined = styles.get(at),
      said = style?.run.findLast((one) => one.code === code)?.value.byte(0)
    if (said === 0 || said === 1) return (said === 1) !== (turns % 2 === 1)
    if (said === 0x81) turns++
    at = style?.base
  }
  return turns % 2 === 1
}
function hasLoop(styles: ReadonlyMap<number, OldStyle>, { number }: OldStyle): boolean {
  const seen = new Set<number>()
  for (let at: number | undefined = number; at !== undefined; at = styles.get(at)?.base) {
    if (seen.has(at)) return true
    seen.add(at)
  }
  return false
}
export function stylesTree(sheet: StyleSheet, names: Names, lists: ReadonlySet<number>, language: string): Element {
  const { styles, fonts } = sheet,
    [ascii, eastAsia, other] = fonts.map((n) => names.fonts[n]),
    ids = names.styles
  const looks = [...styles.values()].map((style): Element => {
    const base =
        style.base === undefined || styles.get(style.base)?.kind !== style.kind || hasLoop(styles, style)
          ? undefined
          : ids.get(style.base),
      next = style.next === undefined || styles.get(style.next)?.kind !== 'paragraph' ? undefined : ids.get(style.next),
      run = runProperties(style.run, names, (code) => toggledIn(styles, style.base, code)),
      paragraph = paragraphProperties(style.paragraph, lists)
    return element(
      'w:style',
      {
        'w:type': style.kind,
        'w:default': style.number === 0 || style.number === 10 ? '1' : undefined,
        'w:styleId': ids.get(style.number),
      },
      [
        setting('w:name', style.name),
        ...(base === undefined ? [] : [setting('w:basedOn', base)]),
        ...(next === undefined || style.kind !== 'paragraph' ? [] : [setting('w:next', next)]),
        ...(style.hidden ? [element('w:semiHidden')] : []),
        ...(style.kind === 'character' || paragraph.children.length === 0 ? [] : [paragraph]),
        ...(style.kind === 'numbering' || run.children.length === 0 ? [] : [run]),
      ],
    )
  })
  return element('w:styles', {}, [
    element('w:docDefaults', {}, [
      element('w:rPrDefault', {}, [
        element('w:rPr', {}, [
          element('w:rFonts', {
            'w:ascii': ascii ?? 'Times New Roman',
            'w:eastAsia': eastAsia,
            'w:hAnsi': other ?? ascii ?? 'Times New Roman',
          }),
          element('w:lang', { 'w:val': language }),
        ]),
      ]),
      element('w:pPrDefault', {}, [element('w:pPr', {}, [setting('w:widowControl', '0')])]),
    ]),
    ...(styles.has(0)
      ? []
      : [
          element('w:style', { 'w:type': 'paragraph', 'w:default': '1', 'w:styleId': 'Normal' }, [
            setting('w:name', 'Normal'),
          ]),
        ]),
    ...looks,
  ])
}
export function fontNames(file: OldFile): readonly string[] {
  const part = file.table('fonts'),
    out: string[] = []
  if (part.length < 4) return out
  const count = part.word(0) === 0xffff ? part.word(2) : part.word(0)
  let at = part.word(0) === 0xffff ? 6 : 4
  for (let i = 0; i < count && at < part.length; i++) {
    const size = part.byte(at) + 1,
      letters = Math.max(0, Math.floor((Math.min(size, part.length - at) - 40) / 2))
    out.push(letters === 0 ? '' : (part.text(at + 40, letters).split('\0')[0] ?? ''))
    at += size
  }
  return out
}
