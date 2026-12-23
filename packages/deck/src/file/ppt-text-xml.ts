import { element, type Element } from '@office/ooxml'
import type { OldInk } from './ppt-ink.ts'
import { ids, numberIn, flagIn, type OldProperties } from './ppt-properties.ts'
import type { OldParagraph, OldRun, OldText } from './ppt-text.ts'
import { lettersOver, paragraphOver, type OldLetterLook, type OldLevel, type OldParagraphLook } from './ppt-styles.ts'

export const unit = 1_587.5
export interface TextSetting {
  readonly ink: OldInk
  readonly fonts: readonly string[]
  readonly levels: readonly OldLevel[]
  readonly link: (number: number) => string | undefined
  readonly footer?: string | undefined
  readonly date?: string | undefined
}
const aligned: readonly string[] = ['l', 'ctr', 'r', 'just', 'dist']
const spacing = (name: string, value: number | undefined): readonly Element[] =>
  value === undefined
    ? []
    : [
        element(name, {}, [
          value >= 0
            ? element('a:spcPct', { val: Math.min(13_200, value) * 1_000 })
            : element('a:spcPts', { val: Math.min(158_400, Math.round(-value * 12.5)) }),
        ]),
      ]
const isWritten = (code: number): boolean =>
  code >= 0x20 ? code !== 0xfffe && code !== 0xffff : code >= 9 && code <= 0xb
const clean = (text: string): string =>
  Array.from({ length: text.length }, (_, i) => (isWritten(text.charCodeAt(i)) ? (text[i] ?? '') : '')).join('')
function bulletOf(look: OldParagraphLook, { ink, fonts }: TextSetting): readonly Element[] {
  if (look.bullet === false) return [element('a:buNone')]
  if (look.bullet !== true) return []
  const { bulletColour, bulletSize, bulletFont, bulletSign = '\u2022' } = look,
    font = bulletFont === undefined ? undefined : fonts[bulletFont],
    sign = clean(bulletSign).replace(/[\uf020-\uf0ff]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xf000))
  return [
    ...(bulletColour === undefined ? [] : [element('a:buClr', {}, [ink.colour(bulletColour)])]),
    ...(bulletSize === undefined || bulletSize === 0
      ? []
      : [
          bulletSize > 0
            ? element('a:buSzPct', { val: Math.max(25, Math.min(400, bulletSize)) * 1_000 })
            : element('a:buSzPts', { val: Math.min(4_000, -bulletSize) * 100 }),
        ]),
    ...(font === undefined || font === '' ? [] : [element('a:buFont', { typeface: clean(font) })]),
    element('a:buChar', { char: sign === '' ? '\u2022' : sign }),
  ]
}
const inPlace = (value: number | undefined): number | undefined =>
  value === undefined ? undefined : Math.max(0, Math.min(51_206_400, Math.round(value * unit)))
export function paragraphXml(
  name: string,
  look: OldParagraphLook,
  setting: TextSetting,
  level: number | undefined,
  more: readonly Element[] = [],
): Element {
  const margin = look.margin,
    hang = look.indent === undefined || margin === undefined ? undefined : Math.round((look.indent - margin) * unit)
  return element(
    name,
    {
      marL: inPlace(margin),
      lvl: level === undefined || level === 0 ? undefined : level,
      indent: hang === undefined ? undefined : Math.max(-51_206_400, Math.min(51_206_400, hang)),
      algn: look.align === undefined ? undefined : aligned[look.align],
      rtl: look.rightToLeft === undefined ? undefined : look.rightToLeft ? '1' : '0',
    },
    [
      ...spacing('a:lnSpc', look.line),
      ...spacing('a:spcBef', look.before),
      ...spacing('a:spcAft', look.after),
      ...bulletOf(look, setting),
      ...more,
    ],
  )
}
const flag = (value: boolean | undefined, on = '1', off = '0'): string | undefined =>
  value === undefined ? undefined : value ? on : off
export function letterXml(name: string, look: OldLetterLook, setting: TextSetting, link?: string): Element {
  const font = look.font === undefined ? undefined : setting.fonts[look.font],
    faces = font === undefined || font === '' ? [] : ['a:latin', 'a:ea', 'a:cs']
  return element(
    name,
    {
      lang: name === 'a:defRPr' ? undefined : 'en-US',
      sz: look.size === undefined || look.size === 0 ? undefined : Math.max(1, Math.min(4_000, look.size)) * 100,
      b: flag(look.bold),
      i: flag(look.italic),
      u: flag(look.underline, 'sng', 'none'),
      baseline: look.raised === undefined ? undefined : Math.max(-100, Math.min(100, look.raised)) * 1_000,
    },
    [
      ...(look.colour === undefined ? [] : [setting.ink.solid(look.colour)]),
      ...faces.map((face) => element(face, { typeface: clean(font ?? '') })),
      ...(link === undefined ? [] : [element('a:hlinkClick', { 'r:id': link })]),
    ],
  )
}
function runXml(run: OldRun, look: OldLetterLook, setting: TextSetting): readonly Element[] {
  const link = run.link === undefined ? undefined : setting.link(run.link),
    about = (): Element => letterXml('a:rPr', look, setting, link)
  const fixed = run.field === 'footer' ? (setting.footer ?? '') : run.field === 'datetime1' ? setting.date : undefined
  if (fixed !== undefined)
    return fixed === '' ? [] : [element('a:r', {}, [about(), element('a:t', {}, [clean(fixed)])])]
  if (run.field !== undefined)
    return [
      element('a:fld', { id: '{B5D7F3A1-6C2E-4F49-8D10-3A9E5C7B2F61}', type: run.field }, [
        about(),
        element('a:t', {}, [run.field === 'slidenum' ? '‹#›' : ' ']),
      ]),
    ]
  return run.text
    .split('\v')
    .flatMap((line, i) => [
      ...(i === 0 ? [] : [element('a:br', {}, [about()])]),
      ...(clean(line) === '' ? [] : [element('a:r', {}, [about(), element('a:t', {}, [clean(line)])])]),
    ])
}
function paragraphOf(paragraph: OldParagraph, setting: TextSetting, whole: boolean): Element {
  const level = setting.levels[paragraph.level] ?? setting.levels.at(-1),
    { margin, indent } = level?.paragraph ?? {},
    look = whole
      ? paragraphOver(level?.paragraph ?? {}, paragraph.look)
      : {
          ...paragraph.look,
          ...(paragraph.look.margin === undefined && paragraph.look.indent === undefined
            ? {}
            : { margin: paragraph.look.margin ?? margin, indent: paragraph.look.indent ?? indent }),
        },
    letters = (own: OldLetterLook): OldLetterLook => (whole ? lettersOver(level?.letters ?? {}, own) : own)
  const bulleted =
    !whole && look.bullet === undefined && (look.bulletSign ?? look.bulletFont ?? look.bulletSize) !== undefined
      ? { ...paragraphOver(level?.paragraph ?? {}, look), bullet: level?.paragraph.bullet }
      : look
  return element('a:p', {}, [
    paragraphXml('a:pPr', bulleted, setting, paragraph.level),
    ...paragraph.runs.flatMap((run) => runXml(run, letters(run.look), setting)),
    letterXml('a:endParaRPr', letters(paragraph.end), setting),
  ])
}
export const levelsXml = (name: string, setting: TextSetting): Element =>
  element(
    name,
    {},
    setting.levels.map(({ paragraph, letters }, i) =>
      paragraphXml(`a:lvl${i + 1}pPr`, paragraph, setting, undefined, [letterXml('a:defRPr', letters, setting)]),
    ),
  )

const anchors: readonly string[] = ['t', 'ctr', 'b', 't', 'ctr', 'b']
export function bodySettings(all: readonly OldProperties[]): Element {
  const inset = (id: number): number | undefined => {
      const value = numberIn(all, id)
      return value === undefined ? undefined : Math.max(0, Math.min(51_206_400, value | 0))
    },
    anchor = numberIn(all, ids.anchor)
  return element(
    'a:bodyPr',
    {
      wrap: numberIn(all, ids.wrap) === 2 ? 'none' : 'square',
      lIns: inset(ids.textLeft),
      tIns: inset(ids.textTop),
      rIns: inset(ids.textRight),
      bIns: inset(ids.textBottom),
      anchor: anchor === undefined ? undefined : anchors[anchor],
      anchorCtr: anchor !== undefined && anchor >= 3 && anchor <= 5 ? '1' : undefined,
    },
    flagIn(all, ids.textFit, 2) === true ? [element('a:spAutoFit')] : [element('a:noAutofit')],
  )
}
export function textXml(
  text: OldText | undefined,
  {
    settings,
    setting,
    whole,
    styles = element('a:lstStyle'),
  }: { readonly settings: Element; readonly setting: TextSetting; readonly whole: boolean; readonly styles?: Element },
): Element {
  const paragraphs =
    text === undefined || text.paragraphs.length === 0
      ? [element('a:p')]
      : text.paragraphs.map((p) => paragraphOf(p, setting, whole))
  return element('p:txBody', {}, [settings, styles, ...paragraphs])
}
