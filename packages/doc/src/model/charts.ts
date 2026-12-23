import { Amount, UserText, isRefusal, refuse, type Context, type Place, type Refusal } from '@office/core'
import {
  chartChoice,
  chartGraphic,
  chartPartKind,
  insteadOfChart,
  overlayId,
  withWorkbookPointer,
  workbookPointerOf,
  workbookId,
  type ChartFiles,
  type ChartReader,
  type ChartSeat,
  type ChartWriter,
  type HasCharts,
  type House,
  type WantedSeat,
  type WritesCharts,
} from '@office/draw'
import {
  bytesOfText,
  canonicalXml,
  child,
  element,
  elementsOf,
  isElement,
  mapElements,
  readXml,
  textOfBytes,
  withAttributes,
  withChildren,
  writeXml,
  type Element,
  type Node,
  type Relation,
} from '@office/ooxml'
import { picturesIn, readSpot, writeSpot, type Picture } from './address.ts'
import { idsIn, withIds, withTargets } from './chart-relations.ts'
import type { Doc, DocReader } from './doc.ts'
import { hashOf, readBlockId, type BlockId } from './ids.ts'
import { roomAt } from './measures.ts'
import { namespaces } from './parts.ts'
import { gapPlace, holderOf } from './places.ts'
import { emu } from './picture-drawing.ts'
import { drawingAt } from './picture-tree.ts'
import { keptXml, readKept } from './steps.ts'
import { fresh, newBlockId, seatAt, seatBefore, type Seat, type Where } from './targets.ts'
import { chartIn, emuPerPoint, firstElement, idOf, withId, wholeOf } from './tree.ts'

const chartNames = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const beside = {
  workbook: {
    element: 'c:externalData',
    relation: 'rIdWorkbook',
    type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package',
    content: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  },
  overlay: {
    element: 'c:userShapes',
    relation: 'rIdShapes',
    type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes',
    content: 'application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml',
  },
} as const
const widest = 468
type Beside = (typeof beside)[keyof typeof beside]
const amount = (n: number): Amount => Amount.parse(n)
const pointing = (chart: Element, what: Beside, id: string): Element =>
  what === beside.workbook
    ? withWorkbookPointer(chart, id)
    : withChildren(
        chart,
        chart.children.map((c) => (isElement(c) && c.name === what.element ? withAttributes(c, { 'r:id': id }) : c)),
      )
function namesSaidOnce(e: Element, known: Element['attributes'] = {}): Element {
  const own = Object.entries(e.attributes).filter(([name, uri]) => !name.startsWith('xmlns') || known[name] !== uri),
    scope = { ...known, ...Object.fromEntries(own.filter(([name]) => name.startsWith('xmlns'))) }
  return {
    ...e,
    attributes: Object.fromEntries(own),
    children: e.children.map((c) => (isElement(c) ? namesSaidOnce(c, scope) : c)),
  }
}
const xmlBytes = (e: Element): Uint8Array => bytesOfText(writeXml(namesSaidOnce(e)))

interface Placed {
  readonly block: BlockId
  readonly paragraph: Element
  readonly picture: Picture
  readonly story: string
  readonly relation: Relation | undefined
}
function placedAt(doc: DocReader, at: string): Placed | undefined {
  const spot = readSpot(at),
    paragraph = spot === undefined ? undefined : doc.find(spot.block),
    story = spot === undefined ? undefined : doc.storyOf(spot.block)
  const picture =
    spot === undefined || paragraph?.name !== 'w:p'
      ? undefined
      : picturesIn(doc, paragraph, spot.block).find((p) => p.chart && p.number === spot.drawing)
  return spot === undefined || paragraph === undefined || story === undefined || picture === undefined
    ? undefined
    : {
        block: spot.block,
        paragraph,
        picture,
        story: story.path,
        relation: doc.relation(story.path, chartIn(picture.drawing)?.attributes['r:id']),
      }
}
const partOf = (placed: Placed | undefined): string | undefined =>
  placed?.relation === undefined || placed.relation.external ? undefined : placed.relation.target
function targetOf(doc: DocReader, path: string, chart: Element, what: Beside): Relation | undefined {
  const found = doc.relation(
    path,
    what === beside.workbook ? workbookPointerOf(chart) : child(chart, what.element)?.attributes['r:id'],
  )
  return found?.external === false && doc.part(found.target) !== undefined ? found : undefined
}

const overlayAt = (doc: DocReader, path: string): Element | undefined => {
  const bytes = doc.media(path)?.bytes
  return bytes === undefined ? undefined : readXml(canonicalXml(textOfBytes(bytes)))
}
function unnamed(doc: DocReader, path: string, chart: Element): readonly Relation[] {
  const named = idsIn(chart)
  return (doc.part(path)?.relations ?? []).filter(
    (r) => !r.external && !named.has(r.id) && doc.part(r.target)?.relations.length === 0,
  )
}

interface Standing {
  readonly seat: Seat
  readonly paragraph: Element
}
const keptStanding = ({ seat, paragraph }: Standing) =>
  keptXml(element('seat', { inside: seat.inside, after: seat.after ?? undefined }, [paragraph]))
function standingIn(seat: ChartSeat): Standing | undefined {
  const kept = seat.kept === undefined ? undefined : readKept(seat.kept),
    inside = readBlockId(kept?.attributes['inside']),
    [paragraph] = kept === undefined ? [] : elementsOf(kept)
  return inside === undefined || paragraph === undefined
    ? undefined
    : { seat: { inside, after: readBlockId(kept?.attributes['after']) ?? null }, paragraph }
}
interface Inline {
  readonly number: string
  readonly name: string
  readonly width: number
  readonly height: number
  readonly relation: string
}
function inlineChart({ number, name, width, height, relation }: Inline): Element {
  return element('w:r', {}, [
    element('w:drawing', {}, [
      element('wp:inline', { distT: 0, distB: 0, distL: 0, distR: 0 }, [
        element('wp:extent', { cx: emu(width), cy: emu(height) }),
        element('wp:effectExtent', { l: 0, t: 0, r: 0, b: 0 }),
        element('wp:docPr', { id: number, name }),
        element('wp:cNvGraphicFramePr'),
        element('a:graphic', { 'xmlns:a': namespaces.a }, [
          element('a:graphicData', { uri: chartNames }, [
            element('c:chart', { 'xmlns:c': chartNames, 'r:id': relation }),
          ]),
        ]),
      ]),
    ]),
  ])
}

function seenCharts(doc: DocReader): ChartReader<Where> {
  const find = (address: string): UserText | Refusal<'invalid'> => {
    const at = drawingAt(doc, address)
    if (isRefusal(at)) return refuse('invalid', `There is no chart at ${address}. Name one such as "chart 1"`)
    return chartIn(at.drawing) === undefined
      ? refuse('invalid', `${address} is not a chart that can be edited`)
      : writeSpot({ block: at.id, drawing: at.number })
  }
  const files = (at: string): ChartFiles | undefined => {
    const path = partOf(placedAt(doc, at)),
      tree = path === undefined ? undefined : doc.chart(path)
    if (path === undefined || tree === undefined) return undefined
    const bytesAt = (what: Beside): Uint8Array | undefined => {
      const found = targetOf(doc, path, tree, what)
      return found === undefined ? undefined : doc.media(found.target)?.bytes
    }
    const workbook = bytesAt(beside.workbook),
      drawn = targetOf(doc, path, tree, beside.overlay)?.target,
      overlay = drawn === undefined ? undefined : overlayAt(doc, drawn),
      named = workbook === undefined ? tree : pointing(tree, beside.workbook, workbookId)
    const xml = withTargets(
      overlay === undefined ? named : pointing(named, beside.overlay, overlayId),
      doc.part(path)?.relations ?? [],
    )
    return {
      xml,
      workbook,
      overlay:
        overlay === undefined || drawn === undefined
          ? undefined
          : withTargets(overlay, doc.part(drawn)?.relations ?? []),
      beside: unnamed(doc, path, tree).flatMap((r) => {
        const part = doc.part(r.target),
          bytes = doc.media(r.target)?.bytes
        return part === undefined || bytes === undefined ? [] : [{ relation: r.type, content: part.type, bytes }]
      }),
    }
  }
  const seatFor = (
    standing: Standing,
    block: BlockId,
    number: string,
    name: string,
    width: number,
    height: number,
  ): ChartSeat => ({
    at: writeSpot({ block, drawing: number }),
    within: UserText.parse(doc.placeOf(standing.seat.after ?? standing.seat.inside)),
    name: UserText.parse(name),
    x: amount(0),
    y: amount(0),
    width: amount(width),
    height: amount(height),
    kept: keptStanding(standing),
  })
  const seat = (
    { on, name = 'Chart', ...wanted }: WantedSeat<Where>,
    context: Context,
  ): ChartSeat | Refusal<'invalid'> => {
    const place = seatAt(doc, on)
    if (isRefusal(place)) return place
    const room = roomAt(doc, place.after ?? (place.inside === doc.body.id ? null : place.inside)),
      width = wanted.width ?? Math.min(room.width, widest),
      height = wanted.height ?? Math.min(width * 0.6, room.height * 0.9)
    const block = newBlockId(doc, context),
      key = fresh(context),
      number = String((hashOf(key) >>> 1) + 1)
    return seatFor(
      {
        seat: place,
        paragraph: withId(
          element('w:p', {}, [inlineChart({ number, name, width, height, relation: `rIdChart${key}` })]),
          block,
        ),
      },
      block,
      number,
      name,
      width,
      height,
    )
  }
  const seatOf = (at: string): ChartSeat | undefined => {
    const placed = placedAt(doc, at),
      place = placed === undefined ? undefined : seatBefore(doc, placed.block)
    if (placed === undefined || place === undefined || isRefusal(place)) return undefined
    const extent = firstElement(placed.picture.drawing, 'wp:extent')?.attributes,
      size = (name: string): number => (wholeOf(extent?.[name]) ?? 0) / emuPerPoint
    return seatFor(
      { seat: place, paragraph: placed.paragraph },
      placed.block,
      placed.picture.number,
      firstElement(placed.picture.drawing, 'wp:docPr')?.attributes['name'] ?? 'Chart',
      size('cx'),
      size('cy'),
    )
  }
  const isRoom = (seat: ChartSeat): boolean => {
    const standing = standingIn(seat)
    return (
      standing !== undefined &&
      doc.storyOf(standing.seat.inside) !== undefined &&
      (standing.seat.after === null ||
        (doc.storyOf(standing.seat.after) !== undefined && holderOf(doc, standing.seat.after) === standing.seat.inside))
    )
  }
  const gapOf = (seat: ChartSeat): Place | undefined => {
    const standing = standingIn(seat)
    return standing === undefined ? undefined : gapPlace(standing.seat.inside, standing.seat.after)
  }
  return {
    gapOf,
    find,
    files,
    held: files,
    house: (): House => ({
      size: 10,
      background: false,
      theme: () => {
        const { theme } = doc.formatting.sheet
        return { colours: theme.colours, heading: theme.major.latin, body: theme.minor.latin }
      },
    }),
    fresh: (now) => now,
    cells: () => undefined,
    seat,
    seatOf,
    isRoom,
  }
}

function writtenCharts(doc: Doc): ChartWriter<Where> {
  const write = (path: string, files: ChartFiles): void => {
    const part = doc.part(path),
      old = doc.chart(path),
      relations = new Map((part?.relations ?? []).map((r) => [r.id, r])),
      name = path.slice(path.lastIndexOf('/') + 1, path.lastIndexOf('.'))
    let { xml } = files
    const carry = (what: Beside, bytes: Uint8Array | undefined, target: string, own?: readonly Relation[]): void => {
      const now = old === undefined ? undefined : targetOf(doc, path, old, what),
        id = now?.id ?? what.relation
      if (bytes === undefined) {
        if (now !== undefined) {
          relations.delete(now.id)
          doc.putPart(now.target, undefined)
        }
        return
      }
      const to = now?.target ?? target,
        there = doc.part(to)
      if (there?.content.kind !== 'bytes' || !sameBytes(there.content.bytes, bytes))
        doc.putPart(to, {
          type: there?.type ?? what.content,
          relations: own ?? there?.relations ?? [],
          content: { kind: 'bytes', bytes },
        })
      relations.set(id, { id, type: now?.type ?? what.type, target: to, external: false })
      xml = pointing(xml, what, id)
    }
    const drawn = old === undefined ? undefined : targetOf(doc, path, old, beside.overlay)?.target,
      overlay =
        files.overlay === undefined
          ? undefined
          : withIds(
              files.overlay,
              drawn === undefined ? [] : (doc.part(drawn)?.relations ?? []),
              drawn === undefined ? undefined : overlayAt(doc, drawn),
            )
    carry(beside.workbook, files.workbook, `word/embeddings/${name}.xlsx`)
    carry(
      beside.overlay,
      overlay === undefined ? undefined : xmlBytes(overlay.tree),
      `word/drawings/${name}.xml`,
      overlay?.relations,
    )
    if (old === undefined)
      for (const [i, b] of (files.beside ?? []).entries()) {
        const kind = b.relation.slice(b.relation.lastIndexOf('/') + 1),
          target = `word/charts/${kind}-${name}.xml`
        doc.putPart(target, { type: b.content, relations: [], content: { kind: 'bytes', bytes: b.bytes } })
        relations.set(`rIdBeside${i + 1}`, { id: `rIdBeside${i + 1}`, type: b.relation, target, external: false })
      }
    const done = withIds(xml, [...relations.values()], old)
    doc.putPart(path, {
      type: chartPartKind(done.tree).content,
      relations: done.relations,
      content: { kind: 'bytes', bytes: xmlBytes(done.tree) },
    })
  }
  return {
    ...seenCharts(doc),
    put: (at, files) => {
      const placed = placedAt(doc, at),
        path = partOf(placed),
        before = path === undefined ? undefined : doc.chart(path)
      if (path === undefined || placed?.relation === undefined) return
      write(path, files)
      const { id } = placed.relation,
        kind = chartPartKind(files.xml)
      if (before === undefined || chartPartKind(before) === kind) return
      doc.change(placed.block, (p) => holdingChart(p, placed.picture.drawing, files.xml, id))
      doc.relate(placed.story, id, { type: kind.relation, target: path, external: false })
    },
    add: (seat, files) => {
      const standing = standingIn(seat),
        story = standing === undefined ? undefined : doc.storyOf(standing.seat.inside),
        id = standing === undefined ? undefined : idOf(standing.paragraph),
        drawing = readSpot(seat.at)?.drawing
      if (standing === undefined || story === undefined || id === undefined || drawing === undefined) return undefined
      const own = picturesIn(doc, standing.paragraph, id).find((p) => p.number === drawing)?.drawing,
        relation = chartIn(own)?.attributes['r:id']
      if (own === undefined || relation === undefined) return undefined
      const path = `word/charts/chart-${id.slice(2)}-${drawing}.xml`
      const held =
        chartPartKind(files.xml).needs === undefined
          ? standing.paragraph
          : holdingChart(standing.paragraph, own, files.xml, relation)
      if (doc.find(id) === undefined) doc.put(standing.seat.inside, standing.seat.after, [held])
      else doc.change(id, () => held)
      write(path, files)
      doc.relate(story.path, relation, { type: chartPartKind(files.xml).relation, target: path, external: false })
      return undefined
    },
    take: (at) => {
      const placed = placedAt(doc, at),
        path = partOf(placed),
        xml = path === undefined ? undefined : doc.chart(path)
      if (placed === undefined || path === undefined || xml === undefined) return
      const { drawing } = placed.picture,
        gone = Object.values(beside)
          .flatMap((what) => targetOf(doc, path, xml, what)?.target ?? [])
          .concat(unnamed(doc, path, xml).map((r) => r.target))
      if (
        doc.inline(placed.paragraph).text.replaceAll('\uFFFC', '') === '' &&
        picturesIn(doc, placed.paragraph, placed.block).length === 1 &&
        !isLastIn(doc, placed.block)
      )
        doc.take([placed.block])
      else doc.change(placed.block, (p) => withDrawing(p, drawing, undefined))
      if (placed.relation !== undefined) doc.relate(placed.story, placed.relation.id, undefined)
      if (!doc.paths.some((p) => doc.part(p)?.relations.some((r) => !r.external && r.target === path) === true))
        for (const p of [path, ...gone]) doc.putPart(p, undefined)
    },
  }
}
function withDrawing(e: Element, drawing: Element, next: Element | undefined): Element {
  return withChildren(
    e,
    e.children.flatMap((c): readonly Node[] => {
      if (!isElement(c)) return [c]
      const whole =
        c === drawing ||
        (c.name === 'mc:AlternateContent' &&
          elementsOf(c).some((branch) => branch.name === 'mc:Choice' && branch.children.includes(drawing)))
      return whole ? (next === undefined ? [] : [next]) : [withDrawing(c, drawing, next)]
    }),
  )
}
const holdingChart = (paragraph: Element, drawing: Element, chart: Element, relation: string): Element =>
  withDrawing(
    paragraph,
    drawing,
    chartChoice(
      chart,
      mapElements(drawing, (e) => (e.name === 'a:graphicData' ? chartGraphic(chart, relation) : e)),
      element('w:t', {}, [insteadOfChart]),
    ),
  )
const isLastIn = (doc: DocReader, block: BlockId): boolean => {
  const holder = doc.storyOf(block)?.pathTo(block).at(-2)
  return holder?.name === 'w:tc' && elementsOf(holder).filter((e) => idOf(e) !== undefined).length === 1
}
const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
  a === b || (a.length === b.length && a.every((x, i) => x === b[i]))
const around = (doc: DocReader) =>
  ({ kind: 'doc', margin: doc.margin, anchorFor: doc.anchorFor, addressOf: doc.addressOf }) as const
export const chartsRead = (doc: DocReader): HasCharts<Where> => ({ ...around(doc), charts: seenCharts(doc) })
export const chartsWritten = (doc: Doc): WritesCharts<Where> => ({
  ...around(doc),
  margin: doc.margin,
  charts: writtenCharts(doc),
})
