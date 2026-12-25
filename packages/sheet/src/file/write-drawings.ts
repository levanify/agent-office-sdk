import { chartChoice, chartGraphic, chartPartKind, insteadOfChart } from '@office/draw'
import {
  attribute,
  child,
  element,
  everyElement,
  mapElements,
  readXml,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import { shownReference, withLinks } from '../calculator/chart-cells.ts'
import { isLoose, type Anchor, type Drawing } from '../model/sheet-parts.ts'
import type { View } from './places.ts'
import { anchorIn, anchorNames } from './read-drawings.ts'
import { declaring, joined, slicesOf, sliceOf, type Slice } from './xml-slices.ts'

export interface DrawingLinks {
  readonly relate: (kind: string, target: string, external: boolean) => string
  readonly partFor: (drawing: Drawing) => string | undefined
}
const names = {
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  xdr: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
} as const
const whole = (n: number): string => String(Math.round(n))
interface Placed {
  readonly row: number
  readonly column: number
  readonly right: number
  readonly down: number
}
export interface PlacedAnchor {
  readonly from: Placed
  readonly to: Placed | undefined
  readonly width: number | undefined
  readonly height: number | undefined
  readonly follows: Anchor['follows']
}
export function placedAnchor(anchor: Anchor, { sheet }: View): PlacedAnchor | undefined {
  const place = (c: Anchor['from']): Placed | undefined => {
    const row = sheet.rows.positionOf(c.row),
      column = sheet.columns.positionOf(c.column)
    return row === undefined || column === undefined
      ? undefined
      : { row: row - 1, column: column - 1, right: c.right, down: c.down }
  }
  const from = place(anchor.from),
    to = anchor.to === undefined ? undefined : place(anchor.to)
  return from === undefined
    ? undefined
    : { from, to, width: anchor.width, height: anchor.height, follows: anchor.follows }
}
const corner = (name: string, c: Placed): Element =>
  element(name, {}, [
    element('xdr:col', {}, [whole(c.column)]),
    element('xdr:colOff', {}, [whole(c.right)]),
    element('xdr:row', {}, [whole(c.row)]),
    element('xdr:rowOff', {}, [whole(c.down)]),
  ])
function anchored(old: Element, at: PlacedAnchor): Element {
  const places: ReadonlySet<string> = new Set(['xdr:from', 'xdr:to', 'xdr:ext', 'xdr:pos']),
    inside = old.children.filter((c) => typeof c !== 'string' && !places.has(c.name)),
    size = element('xdr:ext', { cx: whole(at.width ?? 0), cy: whole(at.height ?? 0) })
  if (isLoose(at) && at.from.row === 0 && at.from.column === 0)
    return withChildren(element('xdr:absoluteAnchor'), [
      element('xdr:pos', { x: whole(at.from.right), y: whole(at.from.down) }),
      size,
      ...inside,
    ])
  if (at.to === undefined)
    return { name: 'xdr:oneCellAnchor', attributes: {}, children: [corner('xdr:from', at.from), size, ...inside] }
  const { editAs: _before, ...attributes } = old.attributes,
    edit = at.follows === 'both' ? undefined : at.follows === 'place' ? 'oneCell' : 'absolute'
  return {
    ...withAttributes({ name: 'xdr:twoCellAnchor', attributes, children: [] }, { editAs: edit }),
    children: [corner('xdr:from', at.from), corner('xdr:to', at.to), ...inside],
  }
}
const frame = (): Element =>
  element('a:xfrm', {}, [element('a:off', { x: 0, y: 0 }), element('a:ext', { cx: 0, cy: 0 })])
const chartHeldIn = (drawing: Drawing): Element | undefined =>
  drawing.kind !== 'chart' || drawing.chart === undefined ? undefined : readXml(drawing.chart)
const chartNeeds = (drawing: Drawing): string => {
  const chart = drawing.chart?.startsWith('<cx:chartSpace') === true ? chartHeldIn(drawing) : undefined
  return chart === undefined ? '' : (chartPartKind(chart).needs?.prefix ?? '')
}
function insteadOf(about: Element): Element {
  return element('xdr:sp', { macro: '', textlink: '' }, [
    element('xdr:nvSpPr', {}, [about, element('xdr:cNvSpPr')]),
    element('xdr:spPr', {}, [
      frame(),
      element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')]),
      element('a:solidFill', {}, [element('a:srgbClr', { val: 'FFFFFF' })]),
    ]),
    element('xdr:txBody', {}, [
      element('a:bodyPr', { anchor: 'ctr' }),
      element('a:lstStyle'),
      element('a:p', {}, [
        element('a:r', {}, [element('a:rPr', { lang: 'en-US', sz: 1100 }), element('a:t', {}, [insteadOfChart])]),
      ]),
    ]),
  ])
}
function chartFrame(chart: Element, about: Element, part: string): Element {
  const { needs } = chartPartKind(chart)
  return chartChoice(
    chart,
    element('xdr:graphicFrame', { macro: '' }, [
      element('xdr:nvGraphicFramePr', {}, [about, element('xdr:cNvGraphicFramePr')]),
      element('xdr:xfrm', {}, frame().children),
      element('a:graphic', {}, [chartGraphic(chart, `${needs === undefined ? 'chart' : 'chartEx'}:${part}`)]),
    ]),
    insteadOf(about),
  )
}
function framedAgain(kept: Element, drawing: Drawing, part: string): Element {
  const needs = chartNeeds(drawing),
    chart = chartHeldIn(drawing),
    shape = [...everyElement(kept)].find((e) => e.name === 'xdr:graphicFrame'),
    about = child(child(shape, 'xdr:nvGraphicFramePr'), 'xdr:cNvPr'),
    now = [...everyElement(kept)].find((e) => e.name === 'mc:Choice')
  if (chart === undefined || about === undefined || (attribute(now, 'Requires') ?? '') === needs) return kept
  const next = chartFrame(chart, about, part)
  return mapElements(kept, (e) =>
    anchorNames.has(e.name)
      ? withChildren(
          e,
          e.children.map((c) =>
            typeof c !== 'string' && (c.name === 'mc:AlternateContent' || c.name === 'xdr:graphicFrame') ? next : c,
          ),
        )
      : e,
  )
}
function fresh(drawing: Drawing, part: string): Element {
  const about = element('xdr:cNvPr', { id: 2, name: drawing.name, descr: drawing.about }),
    close = element('xdr:clientData')
  if (drawing.kind === 'chart')
    return element('xdr:twoCellAnchor', {}, [
      chartFrame(chartHeldIn(drawing) ?? element('c:chartSpace'), about, part),
      close,
    ])
  return element('xdr:twoCellAnchor', {}, [
    element('xdr:pic', {}, [
      element('xdr:nvPicPr', {}, [
        about,
        element('xdr:cNvPicPr', {}, [element('a:picLocks', { noChangeAspect: true })]),
      ]),
      element('xdr:blipFill', {}, [
        element('a:blip', { 'r:embed': `image:${part}` }),
        element('a:stretch', {}, [element('a:fillRect')]),
      ]),
      element('xdr:spPr', {}, [frame(), element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')])]),
    ]),
    close,
  ])
}
function writeOne(
  given: Drawing,
  book: View['book'],
  at: PlacedAnchor,
  links: DrawingLinks,
  number: (preferred: number) => number,
): Element | undefined {
  const drawing = withLinks(given, (link) => shownReference(link, book)),
    part = links.partFor(drawing),
    kept = drawing.kept === undefined ? undefined : readXml(drawing.kept)
  if (kept === undefined && (part === undefined || drawing.kind === 'kept')) return undefined
  const base = kept === undefined ? fresh(drawing, part ?? '') : framedAgain(kept, drawing, part ?? drawing.part ?? ''),
    was = drawing.part
  let first = true
  return mapElements(base, (e) => {
    const moved = anchorNames.has(e.name) ? anchored(e, at) : e
    const named =
      moved.name === 'xdr:cNvPr'
        ? withAttributes(moved, {
            id: number(kept === undefined ? 0 : Number(attribute(moved, 'id'))),
            ...(first ? { name: drawing.name, descr: drawing.about } : {}),
          })
        : moved
    if (moved.name === 'xdr:cNvPr') first = false
    if (!Object.keys(named.attributes).some((a) => a.startsWith('r:'))) return named
    return {
      ...named,
      attributes: Object.fromEntries(
        Object.entries(named.attributes).map(([a, v]) => [a, a.startsWith('r:') ? linked(v, links, was, part) : v]),
      ),
    }
  })
}
function linked(value: string, links: DrawingLinks, was: string | undefined, part: string | undefined): string {
  const m = /^(\w+)([!:])(.*)$/s.exec(value)
  if (m === null) return value
  const [, kind = '', mark, target = ''] = m
  return links.relate(kind, mark === ':' && target === was && part !== undefined ? part : target, mark === '!')
}
export const withRelations = (tree: Element, links: DrawingLinks): Element =>
  mapElements(tree, (e) =>
    Object.keys(e.attributes).some((a) => a.startsWith('r:'))
      ? {
          ...e,
          attributes: Object.fromEntries(
            Object.entries(e.attributes).map(([a, v]) => [
              a,
              a.startsWith('r:') ? linked(v, links, undefined, undefined) : v,
            ]),
          ),
        }
      : e,
  )
export const drawingMeaning = (view: View, drawing: Drawing): string =>
  JSON.stringify({
    ...withLinks(drawing, (link) => shownReference(link, view.book)),
    needs: chartNeeds(drawing),
    chart: undefined,
    overlay: undefined,
    anchor: placedAnchor(drawing.anchor, view),
  })

export function writeDrawings(now: View, before: View, old: string | undefined, links: DrawingLinks): string {
  const file = slicesOf(
    old ??
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<xdr:wsDr xmlns:xdr="${names.xdr}" xmlns:a="${names.a}"/>`,
  )
  const slices = file.children.filter((c) => c.name !== '').filter((c) => anchorIn(readXml(c.text)) !== undefined),
    was = new Map(
      before.sheet.parts.drawings.map(
        (d, i): readonly [string, { readonly drawing: Drawing; readonly slice: Slice | undefined }] => [
          d.id,
          { drawing: d, slice: slices[i] },
        ],
      ),
    )
  const kept = new Map<string, Slice>(),
    used = new Set<number>()
  for (const d of now.sheet.parts.drawings) {
    const same = was.get(d.id)
    if (
      same?.slice === undefined ||
      drawingMeaning(now, d) !== drawingMeaning(before, same.drawing) ||
      (d.part !== undefined && links.partFor(d) !== d.part)
    )
      continue
    kept.set(d.id, same.slice)
    for (const e of everyElement(readXml(same.slice.text)))
      if (e.name === 'xdr:cNvPr') used.add(Number(attribute(e, 'id') ?? 0))
  }
  const reserved = new Set<number>()
  for (const d of now.sheet.parts.drawings)
    if (d.kept !== undefined && !kept.has(d.id)) {
      for (const e of everyElement(readXml(d.kept)))
        if (e.name === 'xdr:cNvPr') reserved.add(Number(attribute(e, 'id')))
    }
  const number = (preferred: number): number => {
    if (preferred > 0 && reserved.has(preferred) && !used.has(preferred)) {
      used.add(preferred)
      return preferred
    }
    let n = 2
    while (used.has(n) || reserved.has(n)) n++
    used.add(n)
    return n
  }
  const next = now.sheet.parts.drawings.flatMap((d) => {
    const same = kept.get(d.id),
      at = placedAnchor(d.anchor, now)
    if (same !== undefined) return [same]
    const written = at === undefined ? undefined : writeOne(d, now.book, at, links, number)
    return written === undefined ? [] : [sliceOf(written)]
  })
  return joined({ ...file, open: declaring(file.open, next.map((s) => s.text).join('')), children: next })
}
export const linkedIds = (text: string): ReadonlySet<string> =>
  new Set([...text.matchAll(/\sr:\w+="([^"]+)"/g)].map((m) => m[1] ?? ''))
