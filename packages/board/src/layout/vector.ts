import { segments } from './media.ts'
import { isRefusal, record, refuse } from '@office/core'
import { layoutText, plainParagraph, shapePath, type FontBook } from '@office/draw'
import { bytesOfText, element, writeXml, type Element } from '@office/ooxml'
import { z } from 'zod'
import { scene, type BoardReader } from '../model/frame.ts'
import { routes } from './routes.ts'

const crop = record({ x: z.number(), y: z.number(), width: z.number().positive(), height: z.number().positive() })
const plain = Object.freeze({ preset: 'rect', fill: '#ffffff', colour: '#192738', bold: false, italic: false, size: 14 })
const translated = (x: number, y: number) => 'translate(' + x + ' ' + y + ')'

export function vector(state: BoardReader | undefined, bounds: z.input<typeof crop>, fonts: FontBook) {
  if (state === undefined) return refuse('deleted', 'Open the board before exporting')
  const region = crop.safeParse(bounds)
  if (!region.success) return refuse('invalid', 'Choose positive export dimensions')
  const { x, y, width, height } = region.data
  const right = x + width, bottom = y + height
  if (!Number.isFinite(right) || !Number.isFinite(bottom) || right <= x || bottom <= y) return refuse('invalid', 'Choose representable bounds')
  const definitions: Element[] = [], contents: Element[] = []
  const warnings = new Set<string>()
  for (const item of scene(state)) {
    const paint = item.paint
    if (paint === null || paint.right <= x || paint.left >= right || paint.bottom <= y || paint.top >= bottom) continue
    const { fill, colour, preset, bold, italic, size } = item.style ?? plain
    const shape = shapePath(preset === 'diamond' ? 'diamond' : 'rect', item.width, item.height)
    if (shape === undefined) return refuse('unsupported', 'Choose a shape supported by the drawing provider')
    const clip = element('rect', {
      x: paint.left - item.x, y: paint.top - item.y,
      width: paint.right - paint.left, height: paint.bottom - paint.top,
    })
    definitions.push(element('clipPath', { id: item.id }, [clip]))
    const angle = item.style?.degrees ?? 0
    const rotate = (content: readonly Element[]) => angle === 0 ? content : [element('g', {
      transform: 'rotate(' + angle + ' ' + item.width / 2 + ' ' + item.height / 2 + ')',
    }, content)]
    const art = item.artwork
    if (art !== undefined) {
      const rendered = art.kind === 'picture' ? [element('image', {
        href: 'data:' + art.type + ';base64,' + art.data, width: item.width, height: item.height,
      })] : segments(art.samples, art.width, art.colour).map(part => element('path', {
        d: part.path, fill: 'none', stroke: part.stroke.colour, 'stroke-width': part.stroke.width, 'stroke-linecap': 'round',
      }))
      contents.push(element('g', { transform: translated(item.x - x, item.y - y), 'clip-path': 'url(#' + item.id + ')' }, rotate(rendered)))
      continue
    }
    const paths = shape.paths.map(outline => element('path', { d: outline.path, fill, stroke: '#44566c' }))
    const font = { family: 'Arial', bold, italic }
    const paragraphs = item.label.split(/\r\n?|\n/).map(text => plainParagraph([{ font, colour, size, text }], { align: 'center' }))
    const layout = layoutText(paragraphs, { frame: shape.textFrame, wrap: true, anchor: 'middle' }, fonts)
    for (const problem of layout.notExact) warnings.add(problem)
    const labels = layout.lines.map(({ line, top, laid }) => element('text', {
      x: shape.textFrame.x + shape.textFrame.width / 2, y: top + line.baseline, 'text-anchor': 'middle', 'font-size': size,
      'font-family': font.family, 'font-weight': bold ? 'bold' : 'normal', 'font-style': italic ? 'italic' : 'normal', fill: colour,
    }, [laid.shaped.text.slice(line.from, line.to)]))
    contents.push(element('g', { transform: translated(item.x - x, item.y - y), 'clip-path': 'url(#' + item.id + ')' }, rotate([...paths, ...labels])))
  }
  const edges = routes(state)
  if (isRefusal(edges)) return edges
  for (const edge of edges) {
    if (edge.points.every(p => p.x < x) || edge.points.every(p => p.x > right) || edge.points.every(p => p.y < y) || edge.points.every(p => p.y > bottom)) continue
    contents.push(element('g', { transform: translated(edge.origin.x - x, edge.origin.y - y) }, [
      element('path', { d: edge.arrow.path, stroke: '#192738', 'stroke-width': 2, fill: 'none' }),
      ...edge.arrow.heads.map(head => element('path', { d: head.path, fill: '#192738' })),
      element('text', { x: edge.label.x - edge.origin.x, y: edge.label.y - edge.origin.y - 4, 'text-anchor': 'middle', 'font-family': 'Arial' }, [edge.label.text]),
    ]))
  }
  const svg = element('svg', { xmlns: 'http://www.w3.org/2000/svg', width, height, viewBox: '0 0 ' + width + ' ' + height, overflow: 'hidden' },
    [element('defs', {}, definitions), ...contents])
  return { bytes: bytesOfText(writeXml(svg)), fontPolicy: 'live text', rasterized: [], warnings: Array.from(warnings) }
}
