import { canDraw, drawChart, oldPictures, openChart, openNewerChart, savedNumbersOnly, type Instruction } from '@office/draw'
import { at, child, element, elementsOf, everyElement, mapElements, textOfBytes, type Element } from '@office/ooxml'
import { toUnits } from '../model/ids.ts'
import type { ShapePosition } from '../model/position.ts'
import { kindOfRelation, readReference } from '../model/relations.ts'
import { chartReference, dataKind } from '../model/shapes.ts'
import { labelledFrame, owned } from './paint-fill.ts'
import { paintingFor, type PageWork } from './page-work.ts'

export const localBox = ({ width, height }: ShapePosition) => ({ x: 0, y: 0, width, height }) as const
function standIn(label: string, why: string, position: ShapePosition, of: string, work: PageWork): readonly Instruction[] {
  work.note(why)
  return labelledFrame(label, localBox(position), paintingFor(work, of))
}
export function drawChartFrame(shown: Element, position: ShapePosition, of: string, work: PageWork): readonly Instruction[] {
  const reference = readReference(chartReference(shown)), tree = reference === undefined || reference.external ? undefined : work.deck.tree(reference.target)
  const newer = tree?.name === 'cx:chartSpace', opened = tree === undefined ? { kind: 'kept' as const, why: 'Its file is not there' } : newer ? openNewerChart(tree) : openChart({ xml: tree })
  if (opened.kind === 'kept') return standIn('Chart', `A chart is not drawn, and a frame stands in its place. ${opened.why}`, position, of, work)
  const { instructions, notExact } = drawChart(opened.chart, localBox(position), work.cache.fonts, { colours: work.palette.colours, heading: work.fonts.heading, body: work.fonts.body })
  notExact.forEach(work.note)
  if (newer) work.note(`A chart is of a newer kind. ${savedNumbersOnly}`)
  return [{ kind: 'group', matrix: [1, 0, 0, 1, 0, 0], inside: instructions, ...owned(of) }]
}
function diagramPart(shown: Element, { deck, around }: PageWork): Element | undefined {
  const drawings = (deck.part(around.path)?.relations ?? []).filter((r) => kindOfRelation(r.type) === 'diagramDrawing'), model = readReference(at(shown, 'a:graphic', 'a:graphicData', 'dgm:relIds')?.attributes['r:dm'])
  const data = model === undefined ? undefined : deck.tree(model.target), wanted = data === undefined ? undefined : everyElement(data).find((e) => e.name === 'dsp:dataModelExt')?.attributes['relId']
  const found = drawings.find((r) => r.id === wanted) ?? (drawings.length === 1 ? drawings[0] : undefined)
  return found === undefined ? undefined : deck.tree(found.target)
}
export function diagramGroup(shown: Element, work: PageWork): Element | undefined {
  const drawing = diagramPart(shown, work), root = child(drawing, 'dsp:spTree'), frame = child(shown, 'p:xfrm'), from = child(frame, 'a:off'), size = child(frame, 'a:ext')
  if (root === undefined || from === undefined || size === undefined) return undefined
  const renamed = mapElements(root, (e) => (e.name.startsWith('dsp:') ? { ...e, name: `p:${e.name.slice(4)}` } : e)), transform = element('a:xfrm', {}, [from, size, element('a:chOff', { x: toUnits(0), y: toUnits(0) }), element('a:chExt', { cx: size.attributes['cx'], cy: size.attributes['cy'] })])
  return element('p:grpSp', {}, [element('p:grpSpPr', {}, [transform]), ...elementsOf(renamed).filter((e) => e.name === 'p:sp' || e.name === 'p:pic' || e.name === 'p:cxnSp' || e.name === 'p:grpSp')])
}
export const objectPicture = (shown: Element): Element | undefined => { const data = at(shown, 'a:graphic', 'a:graphicData'); return data === undefined ? undefined : everyElement(data).find((e) => e.name === 'p:pic') }
function oldObjectPicture(shown: Element, { width, height }: ShapePosition, of: string, { deck, around }: PageWork): readonly Instruction[] | undefined {
  const data = at(shown, 'a:graphic', 'a:graphicData'), shape = data === undefined ? undefined : everyElement(data).find((e) => e.name === 'p:oleObj')?.attributes['spid']
  for (const { type, target, external } of shape === undefined ? [] : deck.part(around.path)?.relations ?? []) {
    const part = external || kindOfRelation(type) !== 'vmlDrawing' ? undefined : deck.part(target), text = part?.content.kind === 'bytes' ? textOfBytes(part.content.bytes) : '', found = oldPictures(text).find((p) => p.shape === shape), media = part?.relations.find((r) => r.id === found?.relation)?.target
    if (found === undefined || media === undefined || !canDraw(deck.media(media)?.bytes)) continue
    return [{ kind: 'picture', media, frame: { x: 0, y: 0, width, height }, ...(found.crop === undefined ? {} : { crop: found.crop }), ...(found.recolour.length === 0 ? {} : { recolour: found.recolour }), ...owned(of) }]
  }
  return undefined
}
export function unknownFrame(shown: Element, position: ShapePosition, of: string, work: PageWork): readonly Instruction[] {
  const old = oldObjectPicture(shown, position, of, work)
  if (old !== undefined) return old
  const kind = dataKind(shown), label = kind.includes('diagram') ? 'Diagram' : kind.includes('ole') ? 'Embedded object' : 'Object'
  return standIn(label, `${label === 'Object' ? 'An object of an unknown kind' : label === 'Diagram' ? 'A diagram without its own drawing' : 'An embedded object without a picture'} is not drawn, and a frame stands in its place`, position, of, work)
}
