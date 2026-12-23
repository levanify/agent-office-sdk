import { element, elementsOf, type Element } from '@office/ooxml'
import { emu, inlinePicture } from '../model/picture-drawing.ts'
import { namespaces } from '../model/parts.ts'
import { withCropped } from '../model/picture-tree.ts'
import { drawnKinds, drawnSettings, drawnText, recordAt, recordsIn, type DrawnSettings } from './drawn-records.ts'
import { OldDrawings, type DrawnShape, type Frame } from './drawn-shapes.ts'
import type { OldFile } from './file-head.ts'
import type { Losses } from './losses.ts'
import { firstPicture, type StoredPicture } from './stored-picture.ts'
import { plexIn } from './stream.ts'

const codes = {
  turned: 0x0004,
  words: 0x0080,
  wordArt: 0x00c0,
  cropTop: 0x0100,
  cropBottom: 0x0101,
  cropLeft: 0x0102,
  cropRight: 0x0103,
  picture: 0x0104,
  fill: 0x0181,
  isFilled: 0x01bf,
  line: 0x01c0,
  lineWidth: 0x01cb,
  hasLine: 0x01ff,
  name: 0x0380,
  description: 0x0381,
  across: 0x038f,
  acrossFrom: 0x0390,
  down: 0x0391,
  downFrom: 0x0392,
} as const
const outlines: ReadonlyMap<number, string> = new Map([
  [1, 'rect'],
  [2, 'roundRect'],
  [3, 'ellipse'],
  [4, 'diamond'],
  [5, 'triangle'],
  [6, 'rtTriangle'],
  [7, 'parallelogram'],
  [8, 'trapezoid'],
  [9, 'hexagon'],
  [10, 'octagon'],
  [11, 'plus'],
  [12, 'star5'],
  [13, 'rightArrow'],
  [20, 'line'],
  [32, 'straightConnector1'],
  [61, 'wedgeRectCallout'],
  [62, 'wedgeRoundRectCallout'],
  [66, 'leftArrow'],
  [67, 'downArrow'],
  [68, 'upArrow'],
  [69, 'leftRightArrow'],
  [75, 'rect'],
  [202, 'rect'],
])
const twip = 635,
  fixed = 65_536
export interface Boxed {
  readonly at: number
  readonly shapes: readonly DrawnShape[]
  readonly flags: number
}
export type Words = (index: number) => readonly Element[] | undefined
export type Kept = (picture: StoredPicture) => string
const shapeSpace = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
const cropOf = (settings: DrawnSettings, name: keyof typeof codes): number =>
  ((settings.get(codes[name])?.value ?? 0) | 0) / fixed
const colour = (value: number | undefined, otherwise: string): string =>
  value === undefined || value >>> 24 !== 0
    ? otherwise
    : [value & 255, (value >> 8) & 255, (value >> 16) & 255]
        .map((n) => n.toString(16).padStart(2, '0'))
        .join('')
        .toUpperCase()
const isOn = (settings: DrawnSettings, code: number, bit: number, otherwise: boolean): boolean => {
  const value = settings.get(code)?.value ?? 0
  return (value & (bit << 16)) === 0 ? otherwise : (value & bit) !== 0
}
const whole = (at: string, to: number, of: number): readonly Element[] => [
  element(at, {}, [String(Math.round(to * of))]),
]

export class PicturesAndBoxes {
  readonly #file: OldFile
  readonly #losses: Losses
  readonly #keep: Kept
  readonly #drawings: OldDrawings
  readonly #next: () => string
  constructor(file: OldFile, losses: Losses, keep: Kept, next: () => string) {
    this.#next = next
    this.#file = file
    this.#losses = losses
    this.#keep = keep
    this.#drawings = new OldDrawings(file)
  }
  floating(part: 'floating' | 'floatingInHeaders', start: number): ReadonlyMap<number, Boxed> {
    const plex = plexIn(this.#file.table(part), 26),
      out = new Map<number, Boxed>()
    for (let i = 0; i < plex.count; i++) {
      const about = plex.data(i),
        frame: Frame = {
          left: about.integer(4),
          top: about.integer(8),
          right: about.integer(12),
          bottom: about.integer(16),
        },
        at = start + (plex.at[i] ?? 0)
      out.set(at, { at, shapes: this.#drawings.shapesOf(about.long(0), frame), flags: about.word(20) })
    }
    return out
  }
  inline(at: number): Element | undefined {
    const { data } = this.#file
    if (!data.holds(at, 44) || data.long(at) < 44 || !data.holds(at, data.long(at)))
      return this.#lost('a damaged picture')
    const part = data.part(at, data.long(at)),
      head = part.word(4),
      from = head + (part.word(6) === 0x66 && part.holds(head, 1) ? 1 + part.byte(head) : 0),
      folder = recordAt(part, from)
    if (folder?.kind !== drawnKinds.shapeFolder) return this.#lost('a picture of a kind we cannot read')
    const settings = drawnSettings(recordsIn(folder.body)),
      stored =
        firstPicture(recordsIn(part.part(folder.end, part.length - folder.end)), this.#file) ??
        this.#drawings.pictures.at(settings.get(codes.picture)?.value ?? 0)
    if (stored === undefined) return this.#lost('a picture of a kind we cannot read')
    const wide = (part.word(28) * part.word(32)) / 20_000,
      tall = (part.word(30) * part.word(34)) / 20_000
    if (wide <= 0 || tall <= 0) return this.#lost('a picture without a size')
    return this.#picture(stored, settings, wide, tall, this.#next())
  }
  anchored({ shapes, flags }: Boxed, words: Words): readonly Element[] {
    if (shapes.length === 0) this.#losses.add('a drawing of a kind we cannot read')
    return shapes.flatMap((shape) => this.#anchor(shape, flags, words) ?? [])
  }
  #lost(what: string): undefined {
    this.#losses.add(what)
    return undefined
  }
  #picture(stored: StoredPicture, settings: DrawnSettings, width: number, height: number, number: string): Element {
    const drawing = inlinePicture({
        relation: this.#keep(stored),
        number,
        name: `Picture ${number}`,
        description: drawnText(settings, codes.description),
        width,
        height,
        turned: 0,
      }),
      [l, t, r, b] = (['cropLeft', 'cropTop', 'cropRight', 'cropBottom'] as const).map((side) => cropOf(settings, side))
    return [l, t, r, b].every((share) => share === 0 || share === undefined)
      ? drawing
      : withCropped(drawing, { left: l ?? 0, top: t ?? 0, right: r ?? 0, bottom: b ?? 0 })
  }
  #anchor(shape: DrawnShape, flags: number, words: Words): Element | undefined {
    const { settings, frame, outline } = shape,
      width = Math.abs(frame.right - frame.left) / 20,
      height = Math.abs(frame.bottom - frame.top) / 20,
      number = settings.get(codes.picture)?.value,
      stored = number === undefined ? undefined : this.#drawings.pictures.at(number)
    if (settings.get(codes.wordArt) !== undefined) return this.#lost('WordArt text')
    const id = this.#next()
    if (stored !== undefined) {
      const inline = this.#picture(stored, settings, width, height, id),
        [graphic] = elementsOf(inline).flatMap((e) => elementsOf(e).filter((x) => x.name === 'a:graphic'))
      return graphic === undefined
        ? undefined
        : this.#placed(shape, flags, { id, name: `Picture ${id}`, width, height, graphic })
    }
    const said = settings.get(codes.words)?.value,
      inside = said === undefined ? undefined : words(said >>> 16),
      outlineName = outlines.get(outline) ?? (inside === undefined ? undefined : 'rect')
    if (outlineName === undefined) return this.#lost('a drawn shape of a kind we cannot read')
    return this.#placed(shape, flags, {
      id,
      name: `${inside === undefined ? 'Shape' : 'Text Box'} ${id}`,
      width,
      height,
      graphic: drawnShape(settings, outlineName, width, height, inside),
    })
  }
  #placed({ settings, frame }: DrawnShape, flags: number, { id, name, width, height, graphic }: Placed): Element {
    const wrap = (flags >> 5) & 15,
      behind = (flags & 0x4000) !== 0 && wrap === 3,
      side = (code: number): number => settings.get(code)?.value ?? 0,
      size = { cx: emu(width), cy: emu(height) }
    const at = (name: string, align: string | undefined, from: string, offset: number): Element =>
      element(
        name,
        { relativeFrom: from },
        align === undefined ? whole('wp:posOffset', offset, twip) : [element('wp:align', {}, [align])],
      )
    const acrossFrom = settings.has(codes.acrossFrom)
        ? (['margin', 'page', 'column', 'character'][side(codes.acrossFrom)] ?? 'column')
        : (['margin', 'page', 'column'][(flags >> 1) & 3] ?? 'column'),
      downFrom = settings.has(codes.downFrom)
        ? (['margin', 'page', 'paragraph', 'line'][side(codes.downFrom)] ?? 'paragraph')
        : (['margin', 'page', 'paragraph'][(flags >> 3) & 3] ?? 'paragraph')
    return element('w:drawing', {}, [
      element(
        'wp:anchor',
        {
          distT: 0,
          distB: 0,
          distL: 114_300,
          distR: 114_300,
          simplePos: 0,
          relativeHeight: Number(id),
          behindDoc: behind ? 1 : 0,
          locked: 0,
          layoutInCell: 1,
          allowOverlap: 1,
        },
        [
          element('wp:simplePos', { x: 0, y: 0 }),
          at(
            'wp:positionH',
            [undefined, 'left', 'center', 'right', 'inside', 'outside'][side(codes.across)],
            acrossFrom,
            Math.min(frame.left, frame.right),
          ),
          at(
            'wp:positionV',
            [undefined, 'top', 'center', 'bottom', 'inside', 'outside'][side(codes.down)],
            downFrom,
            Math.min(frame.top, frame.bottom),
          ),
          element('wp:extent', size),
          element('wp:effectExtent', { l: 0, t: 0, r: 0, b: 0 }),
          wrap === 1
            ? element('wp:wrapTopAndBottom')
            : wrap === 3
              ? element('wp:wrapNone')
              : element('wp:wrapSquare', { wrapText: 'bothSides' }),
          element('wp:docPr', { id, name, descr: drawnText(settings, codes.description) }),
          element('wp:cNvGraphicFramePr'),
          graphic,
        ],
      ),
    ])
  }
}
interface Placed {
  readonly id: string
  readonly name: string
  readonly width: number
  readonly height: number
  readonly graphic: Element
}
function drawnShape(
  settings: DrawnSettings,
  outline: string,
  width: number,
  height: number,
  inside: readonly Element[] | undefined,
): Element {
  const solid = (value: string): Element => element('a:solidFill', {}, [element('a:srgbClr', { val: value })]),
    isLine = outline === 'line' || outline === 'straightConnector1',
    turned = ((settings.get(codes.turned)?.value ?? 0) | 0) / fixed,
    fill = !isLine && isOn(settings, codes.isFilled, 0x10, true),
    line = isOn(settings, codes.hasLine, 0x8, true)
  return element('a:graphic', { 'xmlns:a': namespaces.a }, [
    element('a:graphicData', { uri: shapeSpace }, [
      element('wps:wsp', { 'xmlns:wps': shapeSpace }, [
        element('wps:cNvSpPr', inside === undefined ? {} : { txBox: 1 }),
        element('wps:spPr', {}, [
          element('a:xfrm', { rot: turned === 0 ? undefined : Math.round(turned * 60_000) }, [
            element('a:off', { x: 0, y: 0 }),
            element('a:ext', { cx: emu(width), cy: emu(height) }),
          ]),
          element('a:prstGeom', { prst: outline }, [element('a:avLst')]),
          fill ? solid(colour(settings.get(codes.fill)?.value, 'FFFFFF')) : element('a:noFill'),
          element('a:ln', { w: settings.get(codes.lineWidth)?.value ?? 9525 }, [
            line ? solid(colour(settings.get(codes.line)?.value, '000000')) : element('a:noFill'),
          ]),
        ]),
        ...(inside === undefined ? [] : [element('wps:txbx', {}, [element('w:txbxContent', {}, inside)])]),
        element('wps:bodyPr', { lIns: 91_440, tIns: 45_720, rIns: 91_440, bIns: 45_720 }),
      ]),
    ]),
  ])
}
