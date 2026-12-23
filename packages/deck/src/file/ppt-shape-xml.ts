import { element, type Element } from '@office/ooxml'
import { ids, numberIn, flagIn, type OldProperties } from './ppt-properties.ts'
import type { OldFrame, OldShape } from './ppt-shapes.ts'
import { fillOf, lineOf, type OldInk } from './ppt-ink.ts'
import { piecesIn, type OldText } from './ppt-text.ts'
import type { OldLevel } from './ppt-styles.ts'
import { outlinePath } from './ppt-outline.ts'
import { shapeNames } from './ppt-shape-names.data.ts'
import { bodySettings, levelsXml, textXml, unit, type TextSetting } from './ppt-text-xml.ts'

export interface Holder {
  readonly type: string
  readonly idx?: number | undefined
  readonly text: number
}
export interface SheetSetting {
  readonly ink: OldInk
  readonly fonts: readonly string[]
  readonly foot: { readonly footer?: string | undefined; readonly date?: string | undefined }
  readonly levelsFor: (type: number) => readonly OldLevel[]
  readonly masterShape: (number: number | undefined) => OldShape | undefined
  readonly holderOf: (shape: OldShape) => Holder | undefined
  readonly picture: (index: number) => string | undefined
  readonly link: (number: number) => string | undefined
  readonly note: (text: string) => void
  readonly take: (pieces: number) => void
  readonly forLayout: boolean
}
const textBox = 202,
  pictureKind = 75,
  otherText = 4
const isLine = (kind: number): boolean => kind === 20 || (kind >= 32 && kind <= 40)
const isArt = (kind: number): boolean => (kind >= 24 && kind <= 31) || (kind >= 136 && kind <= 175)
const units = (n: number): number => Math.max(-27_273_042_329_600, Math.min(27_273_042_316_900, Math.round(n * unit)))
const turnOf = (all: readonly OldProperties[]): number => {
  const degrees = ((numberIn(all, ids.turn) ?? 0) | 0) / 65_536
  return ((degrees % 360) + 360) % 360
}
function placed(name: 'a:xfrm', shape: OldShape, all: readonly OldProperties[]): Element {
  const { frame, flipH, flipV, inside } = shape,
    turn = turnOf(all),
    onSide = (turn >= 45 && turn < 135) || (turn >= 225 && turn < 315)
  const wide = Math.max(0, frame.right - frame.left),
    high = Math.max(0, frame.bottom - frame.top),
    [width, height] = onSide ? [high, wide] : [wide, high],
    left = frame.left + (wide - width) / 2,
    top = frame.top + (high - height) / 2
  const pair = (one: string, x: number, y: number): Element => element(one, { x: units(x), y: units(y) }),
    size = (one: string, x: number, y: number): Element => element(one, { cx: units(x), cy: units(y) })
  return element(
    name,
    {
      rot: turn === 0 ? undefined : Math.round(turn * 60_000) % 21_600_000,
      flipH: flipH ? '1' : undefined,
      flipV: flipV ? '1' : undefined,
    },
    [
      pair('a:off', left, top),
      size('a:ext', width, height),
      ...(inside === undefined ? [] : [pair('a:chOff', inside.left, inside.top), sizeInside(inside, size)]),
    ],
  )
}
const sizeInside = (inside: OldFrame, size: (one: string, x: number, y: number) => Element): Element =>
  size('a:chExt', Math.max(0, inside.right - inside.left), Math.max(0, inside.bottom - inside.top))

const kindName = (shape: OldShape, holder: Holder | undefined): string =>
  holder !== undefined
    ? /title/i.test(holder.type)
      ? 'Title'
      : 'Placeholder'
    : shape.members.length > 0
      ? 'Group'
      : numberIn([shape.own], ids.picture) !== undefined
        ? 'Picture'
        : isLine(shape.kind)
          ? 'Line'
          : shape.kind === textBox
            ? 'Text'
            : 'Shape'

const weightOf = (text: OldText | undefined): number =>
  text?.paragraphs.reduce((sum, { runs }) => sum + 1 + runs.reduce((all, run) => all + piecesIn(run.text), 0), 0) ?? 0

export class ShapeWriter {
  readonly #setting: SheetSetting
  #number = 1
  constructor(setting: SheetSetting) {
    this.#setting = setting
  }
  readonly write = (shape: OldShape): readonly Element[] => {
    this.#setting.take(1 + weightOf(shape.text))
    const { own } = shape,
      { masterShape } = this.#setting,
      above = masterShape(shape.master),
      all = [own, ...(above === undefined ? [] : [above.own])]
    if (flagIn(all, ids.shadowFlags, 2) === true || flagIn(all, ids.depthFlags, 8) === true)
      this.#setting.note('Shadows and 3-D looks of this file were left out')
    if (shape.inside !== undefined) return this.#group(shape, all)
    const picture = numberIn([own], ids.picture),
      relation = picture === undefined || picture === 0 ? undefined : this.#setting.picture(picture)
    if (shape.embedded) this.#setting.note('Embedded objects and charts came over as pictures')
    if (relation !== undefined) return [this.#picture(shape, all, relation)]
    if (shape.kind === pictureKind && shape.text === undefined) {
      this.#setting.note('A picture could not be read, and was left out')
      return []
    }
    if (isLine(shape.kind) && shape.text === undefined) return [this.#line(shape, all)]
    return [this.#box(shape, all)]
  }
  #about(name: string, more: string, shape: OldShape, holder?: Holder, inside: readonly Element[] = []): Element {
    const { texts } = shape.own,
      number = ++this.#number,
      said = texts.get(ids.name),
      link = shape.link === undefined ? undefined : this.#setting.link(shape.link)
    return element(name, {}, [
      element(
        'p:cNvPr',
        {
          id: number,
          name: said === undefined || said === '' ? `${kindName(shape, holder)} ${number - 1}` : said.slice(0, 200),
          descr: texts.get(ids.description) ?? texts.get(ids.pictureName),
          hidden: flagIn([shape.own], ids.shapeFlags, 2) === true ? '1' : undefined,
        },
        link === undefined ? [] : [element('a:hlinkClick', { 'r:id': link })],
      ),
      element(
        more,
        shape.kind === textBox && holder === undefined && more === 'p:cNvSpPr' ? { txBox: '1' } : {},
        inside,
      ),
      element('p:nvPr', {}, holder === undefined ? [] : [element('p:ph', { type: holder.type, idx: holder.idx })]),
    ])
  }
  #group(shape: OldShape, all: readonly OldProperties[]): readonly Element[] {
    const about = this.#about('p:nvGrpSpPr', 'p:cNvGrpSpPr', shape)
    return [
      element('p:grpSp', {}, [
        about,
        element('p:grpSpPr', {}, [placed('a:xfrm', shape, all)]),
        ...shape.members.flatMap(this.write),
      ]),
    ]
  }
  #picture(shape: OldShape, all: readonly OldProperties[], relation: string): Element {
    const cut = (id: number): number | undefined => {
      const value = (numberIn([shape.own], id) ?? 0) | 0
      return value === 0 ? undefined : Math.round((value / 65_536) * 100_000)
    }
    const line = lineOf(all, this.#setting.ink, false)
    return element('p:pic', {}, [
      this.#about('p:nvPicPr', 'p:cNvPicPr', shape, undefined, [element('a:picLocks', { noChangeAspect: '1' })]),
      element('p:blipFill', {}, [
        element('a:blip', { 'r:embed': relation }),
        element('a:srcRect', {
          l: cut(ids.cropLeft),
          t: cut(ids.cropTop),
          r: cut(ids.cropRight),
          b: cut(ids.cropBottom),
        }),
        element('a:stretch', {}, [element('a:fillRect')]),
      ]),
      element('p:spPr', {}, [
        placed('a:xfrm', shape, all),
        element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')]),
        this.#fill(all, false),
        line,
      ]),
    ])
  }
  #fill(all: readonly OldProperties[], usual: boolean): Element | undefined {
    const { ink, picture } = this.#setting
    return fillOf({
      all,
      ink,
      usual,
      picture: (index, name) => {
        const relation = picture(index)
        return relation === undefined
          ? undefined
          : element(name, {}, [
              element('a:blip', { 'r:embed': relation }),
              element('a:stretch', {}, [element('a:fillRect')]),
            ])
      },
    })
  }
  #form(shape: OldShape): Element {
    const name = shapeNames.get(shape.kind),
      drawn = name === undefined ? outlinePath(shape.own) : undefined
    if (drawn !== undefined) return drawn
    if (name === undefined && !isArt(shape.kind))
      this.#setting.note('A shape of a kind that PPTX does not have came over as a rectangle')
    return element('a:prstGeom', { prst: name ?? 'rect' }, [
      element(
        'a:avLst',
        {},
        handlesOf(shape).map(([handle, value]) => element('a:gd', { name: handle, fmla: `val ${Math.round(value)}` })),
      ),
    ])
  }
  #line(shape: OldShape, all: readonly OldProperties[]): Element {
    return element('p:cxnSp', {}, [
      this.#about('p:nvCxnSpPr', 'p:cNvCxnSpPr', shape),
      element('p:spPr', {}, [placed('a:xfrm', shape, all), this.#form(shape), lineOf(all, this.#setting.ink, true)]),
    ])
  }
  #box(shape: OldShape, all: readonly OldProperties[]): Element {
    const { ink, fonts, foot, levelsFor, holderOf, link, forLayout } = this.#setting,
      holder = holderOf(shape),
      isPlain = holder === undefined && shape.kind !== textBox && shape.placeholder === undefined,
      art = isArt(shape.kind) ? artText(shape.own) : undefined,
      text = art ?? shape.text,
      type = text?.type ?? holder?.text ?? otherText,
      setting: TextSetting = { ink, fonts, levels: levelsFor(type), link, ...foot },
      whole = holder === undefined || (holder.text !== type && !forLayout) || foots.has(holder.type)
    const words =
      text === undefined && holder === undefined
        ? undefined
        : textXml(text, {
            settings: bodySettings(all),
            setting,
            whole,
            ...(forLayout && holder !== undefined ? { styles: levelsXml('a:lstStyle', setting) } : {}),
          })
    return element('p:sp', {}, [
      this.#about(
        'p:nvSpPr',
        'p:cNvSpPr',
        shape,
        holder,
        holder === undefined ? [] : [element('a:spLocks', { noGrp: '1' })],
      ),
      element('p:spPr', {}, [
        placed('a:xfrm', shape, all),
        this.#form(shape),
        this.#fill(all, isPlain && art === undefined),
        lineOf(all, ink, isPlain && art === undefined),
      ]),
      words,
    ])
  }
}
const callouts: ReadonlySet<number> = new Set([17, 61, 62, 63, 106])
function handlesOf({ kind, own }: OldShape): readonly (readonly [string, number])[] {
  const [first, second] = [ids.adjust, ids.adjustMore].map((id) => {
    const value = own.numbers.get(id)
    return value === undefined ? undefined : ((value | 0) / 21_600) * 100_000
  })
  if (kind === 2) return first === undefined ? [] : [['adj', Math.max(0, Math.min(50_000, first))]]
  if (!callouts.has(kind) || (first ?? second) === undefined) return []
  return [
    ['adj1', (first ?? 6_250) - 50_000],
    ['adj2', (second ?? 120_000) - 50_000],
    ...(kind === 17 || kind === 62 ? [['adj3', 16_667] as const] : []),
  ]
}
const foots: ReadonlySet<string> = new Set(['dt', 'ftr', 'sldNum'])
function artText(own: OldProperties): OldText | undefined {
  const said = own.texts.get(ids.artText)
  if (said === undefined) return undefined
  const size = Math.round((own.numbers.get(ids.artSize) ?? 36 * 65_536) / 65_536),
    look = { size: Math.max(1, Math.min(4_000, size)) }
  return {
    type: otherText,
    paragraphs: said
      .split(/\r\n?|\n/)
      .map((text) => ({ level: 0, look: { align: 1 }, runs: [{ text, look }], end: look })),
  }
}
