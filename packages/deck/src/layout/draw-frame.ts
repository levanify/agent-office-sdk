import { drawChart, openToDraw, type ChartTarget, type Instruction } from '@office/draw'
import { at, child, element, elementsOf, everyElement, mapElements, type Element } from '@office/ooxml'
import { toUnits } from '../model/ids.ts'
import { pictureOfOldObject } from '../model/old-object.ts'
import type { ShapePosition } from '../model/position.ts'
import { kindOfRelation, readReference } from '../model/relations.ts'
import { chartReference, dataKind } from '../model/shapes.ts'
import { scatterGuides } from './scatter-guides.ts'
import { chartDrawings } from './chart-drawings.ts'
import { labelledFrame, owned } from './paint-fill.ts'
import { paintingFor, type PageWork } from './page-work.ts'

export const localBox = ({ width, height }: ShapePosition) => ({ x: 0, y: 0, width, height }) as const
function standIn(
  label: string,
  why: string,
  position: ShapePosition,
  of: string,
  work: PageWork,
): readonly Instruction[] {
  work.note(why)
  return labelledFrame(label, localBox(position), paintingFor(work, of))
}
const labelFlags: ReadonlySet<string> = new Set([
  'c:varyColors',
  'c:delete',
  'c:showLegendKey',
  'c:showVal',
  'c:showCatName',
  'c:showSerName',
  'c:showPercent',
  'c:showBubbleSize',
  'c:showLeaderLines',
])
function chartSettings(e: Element, work: PageWork): void {
  if (!e.name.startsWith('c:') || e.name === 'c:extLst') return
  const key = e.name === 'c:numFmt' ? 'sourceLinked' : 'val'
  const raw = e.attributes[key]
  if (raw !== undefined) {
    const allowed =
      e.name === 'c:barDir'
        ? ['bar', 'col']
        : key === 'sourceLinked' || labelFlags.has(e.name)
          ? ['1', '0', 'true', 'false']
          : undefined
    if (allowed !== undefined && !allowed.includes(raw))
      work.note(
        'Unsupported chart setting ' +
          e.name +
          ' @' +
          key +
          '="' +
          raw +
          '". The export may omit labels or use a different layout.',
      )
  }
  for (const c of elementsOf(e)) chartSettings(c, work)
}
export function drawChartFrame(
  shown: Element,
  position: ShapePosition,
  of: string,
  work: PageWork,
): { readonly instructions: readonly Instruction[]; readonly targets: readonly ChartTarget[] } {
  const reference = readReference(chartReference(shown)),
    tree = reference === undefined || reference.external ? undefined : work.deck.tree(reference.target)
  if (tree?.name === 'c:chartSpace') chartSettings(tree, work)
  const { opened, notes } =
    tree === undefined
      ? { opened: { kind: 'kept' as const, why: 'Its file is not there' }, notes: [] }
      : openToDraw(tree)
  const mixed = opened.kind === 'kept' && tree !== undefined ? scatterGuides(tree, (why) => work.note(why)) : undefined
  const chart = opened.kind === 'kept' ? mixed?.bars : opened.chart
  if (chart === undefined)
    return {
      targets: [],
      instructions: standIn(
        'Chart',
        `A chart is not drawn, and a frame stands in its place. ${opened.kind === 'kept' ? opened.why : ''}`,
        position,
        of,
        work,
      ),
    }
  const { instructions, notExact, targets } = drawChart(
    chart,
    localBox(position),
    work.cache.fonts,
    {
      colours: work.palette.colours,
      heading: work.fonts.heading,
      body: work.fonts.body,
    },
    'page',
    chartDrawings(tree, position, of, work),
    mixed?.guides,
  )
  for (const note of [...notExact, ...notes]) work.note(note)
  return { targets, instructions: [{ kind: 'group', matrix: [1, 0, 0, 1, 0, 0], inside: instructions, ...owned(of) }] }
}
function diagramPart(shown: Element, { deck, around }: PageWork): Element | undefined {
  const drawings = (deck.part(around.path)?.relations ?? []).filter((r) => kindOfRelation(r.type) === 'diagramDrawing'),
    model = readReference(at(shown, 'a:graphic', 'a:graphicData', 'dgm:relIds')?.attributes['r:dm'])
  const data = model === undefined ? undefined : deck.tree(model.target),
    wanted =
      data === undefined
        ? undefined
        : everyElement(data).find((e) => e.name === 'dsp:dataModelExt')?.attributes['relId']
  const found = drawings.find((r) => r.id === wanted) ?? (drawings.length === 1 ? drawings[0] : undefined)
  return found === undefined ? undefined : deck.tree(found.target)
}
export function diagramGroup(shown: Element, work: PageWork): Element | undefined {
  const drawing = diagramPart(shown, work),
    root = child(drawing, 'dsp:spTree'),
    frame = child(shown, 'p:xfrm'),
    from = child(frame, 'a:off'),
    size = child(frame, 'a:ext')
  if (root === undefined || from === undefined || size === undefined) return undefined
  const renamed = mapElements(root, (e) => (e.name.startsWith('dsp:') ? { ...e, name: `p:${e.name.slice(4)}` } : e)),
    transform = element('a:xfrm', {}, [
      from,
      size,
      element('a:chOff', { x: toUnits(0), y: toUnits(0) }),
      element('a:chExt', { cx: size.attributes['cx'], cy: size.attributes['cy'] }),
    ])
  return element('p:grpSp', {}, [
    element('p:grpSpPr', {}, [transform]),
    ...elementsOf(renamed).filter(
      (e) => e.name === 'p:sp' || e.name === 'p:pic' || e.name === 'p:cxnSp' || e.name === 'p:grpSp',
    ),
  ])
}
export const objectPicture = (shown: Element): Element | undefined => {
  const data = at(shown, 'a:graphic', 'a:graphicData')
  return data === undefined ? undefined : everyElement(data).find((e) => e.name === 'p:pic')
}
function oldObjectPicture(
  shown: Element,
  { width, height }: ShapePosition,
  of: string,
  { deck, around }: PageWork,
): readonly Instruction[] | undefined {
  const found = pictureOfOldObject(shown, deck, around.path)
  return found === undefined
    ? undefined
    : [
        {
          kind: 'picture',
          media: found.media,
          frame: { x: 0, y: 0, width, height },
          ...(found.crop === undefined ? {} : { crop: found.crop }),
          ...(found.recolour.length === 0 ? {} : { recolour: found.recolour }),
          ...owned(of),
        },
      ]
}
export function unknownFrame(
  shown: Element,
  position: ShapePosition,
  of: string,
  work: PageWork,
): readonly Instruction[] {
  const old = oldObjectPicture(shown, position, of, work)
  if (old !== undefined) return old
  const kind = dataKind(shown),
    label = kind.includes('diagram') ? 'Diagram' : kind.includes('ole') ? 'Embedded object' : 'Object'
  return standIn(
    label,
    `${label === 'Object' ? 'An object of an unknown kind' : label === 'Diagram' ? 'A diagram without its own drawing' : 'An embedded object without a picture'} is not drawn, and a frame stands in its place`,
    position,
    of,
    work,
  )
}
