import type { FontBook } from '../fonts/font-book.ts'
import { readMetafile, type MetafileDrawing } from '../metafiles/read-metafile.ts'
import type { Frame, Instruction, Recolouring, Tile } from '../model/drawing.ts'
import { naturalSize, pixelSize } from '../pictures/natural-size.ts'
import { pictureKind, typeOfKind } from '../pictures/picture-kind.ts'
import { fits, mirroredPixels, repeatedPixels, type Pixels } from '../pictures/pixels.ts'
import { readTiff } from '../pictures/read-tiff.ts'
import { recolour, recolourKey } from '../pictures/recolour.ts'
import { unpackedPicture } from '../pictures/unpacked-picture.ts'
import { recolouredMarks, widened } from './recoloured-marks.ts'

export interface Crop { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number }
export interface ShownPicture<Image> {
  readonly width: number
  readonly height: number
  readonly image: Image | undefined
  readonly inside: (media: string) => ShownPicture<Image> | undefined
  readonly recoloured: (changes: readonly Recolouring[] | undefined) => ShownPicture<Image>
  readonly placed: (frame: Frame, crop: Crop | undefined) => Instruction
  readonly tiled: (frame: Frame, tile: Tile) => { readonly picture: ShownPicture<Image>; readonly mark: Instruction }
}
export interface PictureTools<Image> {
  readonly decoded: (bytes: Uint8Array, type: string) => Promise<{ readonly image: Image; readonly width: number; readonly height: number } | undefined>
  readonly fromPixels: (pixels: Pixels) => Image
  readonly pixelsOf: (image: Image, width: number, height: number) => Pixels
  readonly close: (image: Image) => void
  readonly words: (bytes: Uint8Array, encoding: string) => string
}
interface Opened<Image> { readonly width: number; readonly height: number; readonly image?: Image; readonly bytes?: Uint8Array; readonly marks?: readonly Instruction[]; readonly inside?: ReadonlyMap<string, OpenedPicture<Image>>; readonly notes?: readonly string[] }
const thinnest = 0.5, margin = 1, fewTiles = 60, widestMosaic = 2_048, one = 'tile'
const box = (x: number, y: number, width: number, height: number): string => `M${x} ${y}H${x + width}V${y + height}H${x}Z`

export class OpenedPicture<Image> implements ShownPicture<Image> {
  readonly width: number
  readonly height: number
  readonly image: Image | undefined
  readonly bytes: Uint8Array | undefined
  readonly notes: readonly string[]
  readonly #marks: readonly Instruction[]
  readonly #inside: ReadonlyMap<string, OpenedPicture<Image>>
  readonly #tools: PictureTools<Image>
  readonly #others = new Map<string, OpenedPicture<Image>>()
  readonly #widened = new Map<number, readonly Instruction[]>()
  constructor({ width, height, image, bytes, marks = [], inside = new Map(), notes = [] }: Opened<Image>, tools: PictureTools<Image>) {
    this.width = width
    this.height = height
    this.image = image
    this.bytes = bytes
    this.notes = notes
    this.#marks = marks
    this.#inside = inside
    this.#tools = tools
  }
  readonly inside = (media: string): OpenedPicture<Image> | undefined => this.#inside.get(media)
  readonly recoloured = (changes: readonly Recolouring[] | undefined): OpenedPicture<Image> => {
    if (changes === undefined || changes.length === 0) return this
    const key = recolourKey(changes), known = this.#others.get(key) ?? this.#changed(changes)
    this.#others.set(key, known)
    return known
  }
  #changed(changes: readonly Recolouring[]): OpenedPicture<Image> {
    const { width, height, image, notes } = this
    if (image === undefined) return new OpenedPicture({ width, height, notes, marks: recolouredMarks(this.#marks, changes), inside: new Map([...this.#inside].map(([name, one]) => [name, one.recoloured(changes)])) }, this.#tools)
    const pixels = this.#tools.pixelsOf(image, width, height)
    recolour(pixels.data, changes)
    return new OpenedPicture({ width, height, notes, image: this.#tools.fromPixels(pixels) }, this.#tools)
  }
  readonly placed = (frame: Frame, crop: Crop | undefined): Instruction => {
    const { left, top, right, bottom } = crop ?? { left: 0, top: 0, right: 0, bottom: 0 }, across = frame.width / Math.max(1e-6, (1 - left - right) * this.width), down = frame.height / Math.max(1e-6, (1 - top - bottom) * this.height), room = crop === undefined ? margin : 0
    return { kind: 'clip', path: box(frame.x - room, frame.y - room, frame.width + room * 2, frame.height + room * 2), inside: [{ kind: 'group', matrix: [across, 0, 0, down, frame.x - left * this.width * across, frame.y - top * this.height * down], inside: this.#thickFor(Math.sqrt(Math.abs(across * down))) }] }
  }
  #mosaic(times: number, flip: Tile['flip']): OpenedPicture<Image> | undefined {
    const { image, width, height } = this, key = `${times}${flip ?? ''}`, known = this.#others.get(key)
    if (known !== undefined || image === undefined) return known
    const pixels = this.#tools.pixelsOf(image, width, height), side = flip === undefined ? times : times / 2, all = repeatedPixels(flip === undefined ? pixels : mirroredPixels(pixels, flip), side), made = new OpenedPicture({ width: all.width, height: all.height, image: this.#tools.fromPixels(all) }, this.#tools)
    this.#others.set(key, made)
    return made
  }
  readonly tiled = (frame: Frame, { frame: tile, flip }: Tile): { readonly picture: OpenedPicture<Image>; readonly mark: Instruction } => {
    const count = frame.width / tile.width * (frame.height / tile.height), longest = Math.max(this.width, this.height), inside: Instruction[] = []
    let times = flip === undefined ? 1 : 2
    while (count / (times * times) > fewTiles && longest * times * 2 <= widestMosaic) times *= 2
    const large = this.image === undefined || times === 1 ? undefined : this.#mosaic(times, flip), step = large === undefined ? 1 : times, width = tile.width * step, height = tile.height * step, firstX = Math.floor((frame.x - tile.x) / width), firstY = Math.floor((frame.y - tile.y) / height)
    for (let row = firstY; tile.y + row * height < frame.y + frame.height; row++) for (let column = firstX; tile.x + column * width < frame.x + frame.width; column++) {
      const x = tile.x + column * width, y = tile.y + row * height, across = large === undefined && (flip === 'x' || flip === 'xy') && column % 2 !== 0 ? -1 : 1, down = large === undefined && (flip === 'y' || flip === 'xy') && row % 2 !== 0 ? -1 : 1
      const mark: Instruction = { kind: 'picture', media: one, frame: { x: 0, y: 0, width, height } }
      inside.push(across === 1 && down === 1 ? { ...mark, frame: { x, y, width, height } } : { kind: 'group', matrix: [across, 0, 0, down, across < 0 ? x + width : x, down < 0 ? y + height : y], inside: [mark] })
    }
    return { picture: new OpenedPicture({ width: 1, height: 1, inside: new Map([[one, large ?? this]]) }, this.#tools), mark: { kind: 'clip', path: box(frame.x, frame.y, frame.width, frame.height), inside } }
  }
  #thickFor(scale: number): readonly Instruction[] {
    const least = Math.round(thinnest / Math.max(1e-4, scale) * 200) / 200, known = this.#widened.get(least) ?? widened(this.#marks, least)
    this.#widened.set(least, known)
    return known
  }
  readonly close = (): void => {
    if (this.image !== undefined) this.#tools.close(this.image)
    for (const one of [...this.#others.values(), ...this.#inside.values()]) one.close()
    this.#others.clear()
  }
}
async function metafile(bytes: Uint8Array, fonts: FontBook, words: PictureTools<unknown>['words']): Promise<MetafileDrawing | undefined> {
  const read = (): MetafileDrawing | undefined => readMetafile(bytes, { fonts, decode: words }), first = read(), faces = (): readonly unknown[] => (first?.families ?? []).map((family) => fonts.face({ family, bold: false, italic: false })), before = faces()
  if (first === undefined || before.length === 0) return first
  await fonts.want(first.families)
  return faces().every((face, i) => face === before[i]) ? first : read()
}
export async function openAnyPicture<Image>(given: Uint8Array, tools: PictureTools<Image>, fonts: FontBook): Promise<OpenedPicture<Image> | undefined> {
  const bytes = unpackedPicture(given), kind = bytes === undefined ? undefined : pictureKind(bytes)
  if (bytes === undefined || kind === undefined) return undefined
  if (kind === 'tiff') {
    const read = readTiff(bytes), size = naturalSize(bytes)
    return read.kind === 'refused' || size === undefined ? undefined : new OpenedPicture({ width: read.pixels.width, height: read.pixels.height, image: tools.fromPixels(read.pixels) }, tools)
  }
  if (kind !== 'emf' && kind !== 'wmf') {
    const size = pixelSize(bytes)
    if (size !== undefined && !fits(size.width, size.height)) return undefined
    const made = await tools.decoded(bytes, typeOfKind(kind))
    return made === undefined || made.width <= 0 || made.height <= 0 ? undefined : new OpenedPicture({ ...made, ...(kind === 'png' || kind === 'jpeg' ? { bytes } : {}) }, tools)
  }
  const drawing = await metafile(bytes, fonts, tools.words)
  if (drawing === undefined) return undefined
  const inside = await Promise.all([...drawing.inside].map(async ([name, one]): Promise<readonly [string, OpenedPicture<Image>] | undefined> => {
    if (one.kind === 'pixels') return [name, new OpenedPicture({ width: one.pixels.width, height: one.pixels.height, image: tools.fromPixels(one.pixels) }, tools)]
    const opened = await openAnyPicture(one.bytes, tools, fonts)
    return opened === undefined ? undefined : [name, opened]
  })), found = inside.filter((one) => one !== undefined)
  return new OpenedPicture({ width: drawing.width, height: drawing.height, marks: drawing.marks, inside: new Map(found), notes: [...drawing.notes, ...(found.length < inside.length ? ['A picture inside a metafile cannot be read, and is left out'] : [])] }, tools)
}
