import { Result, Schema } from 'effect'
import { readAs, Amount, KeptXml, UserText, isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { child, element, isElement, withAttributes, withChildren, type Element } from '@office/ooxml'
import {
  besideChart,
  besideIds,
  chartPartKind,
  isStyleRelation,
  keptAround,
  readAround,
  styleChange,
  type AroundChart,
  overlayId,
  plainTheme,
  withWorkbookPointer,
  workbookId,
  workbookPointerOf,
  type ChartFiles,
  type ChartSeat,
  type ChartWriter,
  type House,
  type PartBeside,
  type WantedSeat,
} from '@office/draw'
import { anchorOf, placeAt } from './address.ts'
import { applyChanges } from './changes.ts'
import { paletteOf } from './colour.ts'
import type { Deck } from './deck.ts'
import { ShapeId, SlideId } from './ids.ts'
import { surroundings } from './inherit.ts'
import { ownPosition } from './moving.ts'
import { aroundIn, framedFor, newChartFrame } from './new-shape.ts'
import { bytesPart, keptXml, readKept, treeOf, treePart, withTree, writtenPart, type Part } from './parts.ts'
import { onSlide, plain, readTransform, transformOf } from './position.ts'
import {
  kindOfRelation,
  readReference,
  referenceTo,
  referencesIn,
  relationTypes,
  targetIn,
  type PartRelation,
} from './relations.ts'
import { changeShape, freeName, numberFor, numberOfShape, shapeAt, shownChoice, topOf } from './shape-tree.ts'
import { chartReference, placeholderOf, textBodyOf, type ShapeView } from './shapes.ts'
import { newShapeId, shapeAtAddress, slideAt } from './targets.ts'
import { bodyText } from './text-body.ts'

const partTypes = {
  workbook: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  overlay: 'application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml',
} as const
interface Beside {
  readonly workbook: string | undefined
  readonly overlay: string | undefined
}
const pointerIn = (pointer: string | undefined): string | undefined => {
  return readReference(pointer)?.external === false ? pointer : undefined
}
const inside = (reference: string | undefined): string | undefined => {
  const r = readReference(reference)
  return r === undefined || r.external ? undefined : r.target
}
const beside = (chart: Element): Beside => ({
  workbook: inside(workbookPointerOf(chart)),
  overlay: targetIn(child(chart, 'c:userShapes')),
})
const partIn = (frame: Element): string | undefined => inside(chartReference(shownChoice(frame) ?? frame))
const pointingAt = (chart: Element, name: string, id: string): Element =>
  withChildren(
    chart,
    chart.children.map((c) => (isElement(c) && c.name === name ? withAttributes(c, { 'r:id': id }) : c)),
  )
const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
  a === b || (a.length === b.length && a.every((x, i) => x === b[i]))
const amount = (n: number): Amount => Schema.decodeUnknownSync(Amount)(n),
  seenTop = 'office:above'

export class DeckCharts implements ChartWriter<string> {
  readonly #deck: Deck
  constructor(deck: Deck) {
    this.#deck = deck
  }
  readonly find = (address: string): UserText | Refusal<'invalid'> => {
    const place = shapeAtAddress(this.#deck, address)
    if (isRefusal(place)) return place
    return place.shape.kind === 'chart'
      ? anchorOf({ slide: place.slide, shape: place.shape })
      : refuse('invalid', `"${place.shape.name}" is a ${place.shape.kind}, not a chart`)
  }
  #partOf(at: string): string | undefined {
    const shape = placeAt(this.#deck, at)?.shape
    return shape === undefined ? undefined : partIn(shape.shown)
  }
  readonly files = (at: string): ChartFiles | undefined => {
    const path = this.#partOf(at),
      tree = path === undefined ? undefined : this.#deck.tree(path)
    if (tree === undefined) return undefined
    const { workbook, overlay } = beside(tree),
      book = workbook === undefined ? undefined : this.#deck.media(workbook)?.bytes,
      drawn = overlay === undefined ? undefined : this.#deck.tree(overlay)
    const xml = book === undefined ? tree : withWorkbookPointer(tree, workbookId)
    return {
      xml: drawn === undefined ? xml : pointingAt(xml, 'c:userShapes', overlayId),
      workbook: book,
      overlay: drawn,
      beside: this.#unnamed(path).flatMap((r) => {
        const part = this.#deck.part(r.target)
        return part === undefined ? [] : [{ relation: r.type, content: part.type, bytes: writtenPart(part).bytes }]
      }),
    }
  }
  #unnamed(path: string | undefined): readonly PartRelation[] {
    const part = path === undefined ? undefined : this.#deck.part(path),
      named = part === undefined ? new Set<string>() : new Set(referencesIn(treeOf(part)).map((r) => r.target))
    return (part?.relations ?? []).filter(
      (r) => !r.external && !named.has(r.target) && this.#deck.part(r.target)?.relations.length === 0,
    )
  }
  readonly house = (at: string): House => ({
    size: 12,
    background: false,
    theme: () => {
      const id = at.split('/')[0],
        slide = this.#deck.slides.find((s) => s.id === id),
        around = slide === undefined ? undefined : surroundings(this.#deck, slide.path)
      return around === undefined ? plainTheme() : { ...plainTheme(), colours: paletteOf(around).colours }
    },
  })
  readonly held = (at: string): ChartFiles | undefined => this.files(at)
  readonly fresh = (files: ChartFiles): ChartFiles => files
  readonly cells = (): undefined => undefined
  readonly seat = (wanted: WantedSeat<string>, context: Context): ChartSeat | Refusal<'invalid'> => {
    const deck = this.#deck,
      slide = slideAt(deck, wanted.on)
    if (isRefusal(slide)) return slide
    const tree = deck.tree(slide.path),
      box = wanted.on.includes('/') || wanted.on.startsWith('s_') ? this.#emptyBox(wanted.on) : undefined
    if (isRefusal(box)) return box
    const { width, height } = deck.size,
      whole = box?.frame ?? { x: width * 0.06, y: height * 0.24, width: width * 0.88, height: height * 0.66 }
    const place = {
      x: wanted.x ?? whole.x,
      y: wanted.y ?? whole.y,
      width: wanted.width ?? whole.width,
      height: wanted.height ?? whole.height,
    }
    const id = box?.shape.id ?? newShapeId(context),
      number = box === undefined ? numberFor(id, tree) : Number(numberOfShape(box.shape.element)),
      name = wanted.name ?? freeName(tree, 'Chart')
    const frame = newChartFrame(
        { id, number, name, description: undefined, position: plain(place) },
        element('c:chart', { 'r:id': referenceTo(relationTypes.chart, this.#freePath('charts/chart', id, 'xml')) }),
        box?.placeholder,
      ),
      top = topOf(tree)
    return {
      at: Schema.decodeUnknownSync(UserText)(`${slide.id}/${id}`),
      within: Schema.decodeUnknownSync(UserText)(slide.id),
      name: Schema.decodeUnknownSync(UserText)(name),
      x: amount(place.x),
      y: amount(place.y),
      width: amount(place.width),
      height: amount(place.height),
      kept: keptXml(box !== undefined || top === undefined ? frame : withAttributes(frame, { [seenTop]: top })),
    }
  }
  #emptyBox(address: string):
    | {
        readonly shape: ShapeView
        readonly placeholder: Element
        readonly frame: Pick<ReturnType<typeof readTransform>, 'x' | 'y' | 'width' | 'height'>
      }
    | Refusal<'invalid'> {
    const place = shapeAtAddress(this.#deck, address)
    if (isRefusal(place)) return place
    const { shape, slide } = place,
      around = surroundings(this.#deck, slide.path),
      placeholder = placeholderOf(shape.element),
      frame = around === undefined ? undefined : ownPosition(around, shape.element)
    return placeholder === undefined ||
      frame === undefined ||
      shape.element.name !== 'p:sp' ||
      bodyText(textBodyOf(shape.element)) !== ''
      ? refuse('invalid', `"${shape.name}" is not an empty box of the layout. Name the slide instead`)
      : { shape, placeholder, frame }
  }
  readonly seatOf = (at: string): ChartSeat | undefined => {
    const place = placeAt(this.#deck, at),
      shape = place?.shape,
      transform = shape === undefined ? undefined : transformOf(shape.shown)
    if (place === undefined || shape === undefined || transform === undefined) return undefined
    const { x, y, width, height } = onSlide(readTransform(transform), shape.groups)
    return {
      at: Schema.decodeUnknownSync(UserText)(at),
      within: Schema.decodeUnknownSync(UserText)(place.slide.id),
      name: Schema.decodeUnknownSync(UserText)(shape.name),
      x: amount(x),
      y: amount(y),
      width: amount(width),
      height: amount(height),
      kept: keptXml(shape.element),
    }
  }
  readonly isRoom = (seat: ChartSeat): boolean =>
    this.#deck.slide(Schema.decodeUnknownSync(SlideId)(seat.within)) !== undefined
  #freePath(folder: string, id: string, ending: string): string {
    const name = `ppt/${folder}-${id.slice(2)}`
    let path = `${name}.${ending}`
    for (let n = 2; this.#deck.part(path) !== undefined; n++) path = `${name}-${n}.${ending}`
    return path
  }
  #writtenIn(book: Uint8Array): Part['from'] {
    for (const path of this.#deck.paths) {
      const part = this.#deck.part(path)
      if (part?.from !== undefined && part.content.kind === 'bytes' && sameBytes(part.content.bytes, book))
        return part.from
    }
    return undefined
  }
  #styles({ relations }: Part): readonly (PartBeside & { readonly target: string })[] {
    return relations.flatMap(({ type, target }) => {
      const its = isStyleRelation(type) ? this.#deck.part(target) : undefined
      return its === undefined ? [] : [{ relation: type, content: its.type, bytes: writtenPart(its).bytes, target }]
    })
  }
  #write(path: string, id: string, files: ChartFiles, around?: AroundChart): void {
    const deck = this.#deck,
      before = deck.tree(path),
      old = before === undefined ? { workbook: undefined, overlay: undefined } : beside(before)
    let xml = files.xml
    if (files.workbook !== undefined) {
      const at = old.workbook ?? this.#freePath('embeddings/workbook', id, 'xlsx'),
        part = deck.part(at)
      if (part?.content.kind !== 'bytes' || !sameBytes(part.content.bytes, files.workbook))
        deck.putPart(
          at,
          part === undefined
            ? { ...bytesPart(partTypes.workbook, files.workbook), from: this.#writtenIn(files.workbook) }
            : { ...part, content: { kind: 'bytes', bytes: files.workbook } },
        )
      xml = withWorkbookPointer(
        xml,
        pointerIn(workbookPointerOf(before)) ?? referenceTo(relationTypes.chartWorkbook, at),
      )
    } else if (old.workbook !== undefined) deck.putPart(old.workbook, undefined)
    if (files.overlay !== undefined) {
      const at = old.overlay ?? this.#freePath('drawings/chart-drawing', id, 'xml')
      if (deck.part(at) === undefined) deck.putPart(at, treePart(partTypes.overlay, files.overlay))
      else deck.putTree(at, files.overlay)
      xml = pointingAt(
        xml,
        'c:userShapes',
        pointerIn(child(before, 'c:userShapes')?.attributes['r:id']) ?? referenceTo(relationTypes.chartShapes, at),
      )
    } else if (old.overlay !== undefined) deck.putPart(old.overlay, undefined)
    const kind = chartPartKind(xml),
      { content } = around ?? kind,
      part = deck.part(path)
    const written = (b: PartBeside, relationId: string): PartRelation => {
      const at = this.#freePath(`charts/${kindOfRelation(b.relation)}`, id, 'xml')
      deck.putPart(at, bytesPart(b.content, b.bytes))
      return { id: relationId, type: b.relation, target: at, external: false, referenced: false }
    }
    const withIds = (parts: readonly PartBeside[]): readonly PartRelation[] => {
      const ids = besideIds(parts)
      return parts.map((b, i) => written(b, ids[i] ?? ''))
    }
    if (part === undefined || before === undefined) {
      const parts = besideChart(xml, files.beside ?? [])
      deck.putPart(path, treePart(content, xml, withIds(parts)))
      return
    }
    const { gone, missing } = styleChange(xml, this.#styles(part)),
      targets = new Set(gone.map((g) => g.target)),
      sameKind = chartPartKind(before) === kind
    if (sameKind && gone.length + missing.length === 0) {
      deck.putTree(path, xml)
      return
    }
    for (const target of targets) deck.putPart(target, undefined)
    const next = withTree(part, xml)
    deck.putPart(path, {
      ...next,
      type: sameKind ? part.type : content,
      relations: [...next.relations.filter((r) => !targets.has(r.target)), ...withIds(missing)],
    })
  }
  readonly put = (at: string, files: ChartFiles, kept?: KeptXml): KeptXml | undefined => {
    const path = this.#partOf(at),
      shape = placeAt(this.#deck, at)?.shape
    if (path === undefined || shape === undefined) return undefined
    const before = this.#deck.tree(path),
      slide = placeAt(this.#deck, at)?.slide,
      tree = slide === undefined ? undefined : this.#deck.tree(slide.path),
      around = readAround(kept),
      type = this.#deck.part(path)?.type,
      old = tree === undefined ? undefined : shapeAt(tree, shape.id)
    this.#write(path, shape.id, files, around)
    if (
      before === undefined ||
      slide === undefined ||
      tree === undefined ||
      chartPartKind(before) === chartPartKind(files.xml)
    )
      return undefined
    this.#deck.putTree(
      slide.path,
      changeShape(tree, shape.id, (e) => framedFor(e, files.xml, path, around)),
    )
    const was =
      old === undefined || type === undefined || chartPartKind(before).needs === undefined
        ? undefined
        : aroundIn(old, type)
    return was === undefined ? undefined : keptAround(was)
  }
  readonly add = (seat: ChartSeat, files: ChartFiles): KeptXml | undefined => {
    const deck = this.#deck,
      slide = deck.slide(Schema.decodeUnknownSync(SlideId)(seat.within)),
      tree = slide === undefined ? undefined : deck.tree(slide.path)
    if (slide === undefined || tree === undefined || seat.kept === undefined) return undefined
    const id = Schema.decodeUnknownSync(ShapeId)(seat.at.split('/')[1]),
      was = shapeAt(tree, id),
      kept = readKept(seat.kept),
      top = readAs(ShapeId, kept.attributes[seenTop]),
      bare = withAttributes(kept, { [seenTop]: undefined }),
      path = partIn(bare)
    if (path === undefined) return undefined
    const frame = framedFor(bare, files.xml, path)
    this.#write(path, id, files)
    if (was === undefined)
      applyChanges(deck, {
        changes: [
          {
            kind: 'addShape',
            slide: slide.id,
            ...(Result.isSuccess(top) ? { after: top.success, before: 'end' as const } : { after: topOf(tree) }),
            xml: keptXml(frame),
          },
        ],
      })
    else
      deck.putTree(
        slide.path,
        changeShape(tree, id, () => frame),
      )
    return was === undefined ? undefined : keptXml(was)
  }
  readonly take = (at: string, was: KeptXml | undefined): void => {
    const deck = this.#deck,
      place = placeAt(deck, at),
      shape = place?.shape,
      path = this.#partOf(at)
    if (place === undefined || shape === undefined || path === undefined) return
    const chart = deck.tree(path),
      tree = deck.tree(place.slide.path),
      old = chart === undefined ? undefined : beside(chart),
      gone = [path, old?.workbook, old?.overlay, ...this.#unnamed(path).map((r) => r.target)].flatMap((p) =>
        p === undefined ? [] : [Schema.decodeUnknownSync(UserText)(p)],
      )
    if (was !== undefined && tree !== undefined)
      deck.putTree(
        place.slide.path,
        changeShape(tree, shape.id, () => readKept(was)),
      )
    applyChanges(deck, {
      changes: [
        ...(was === undefined ? [{ kind: 'removeShape', slide: place.slide.id, shape: shape.id } as const] : []),
        ...gone.map((p) => ({ kind: 'dropPart', path: p }) as const),
      ],
    })
  }
}
