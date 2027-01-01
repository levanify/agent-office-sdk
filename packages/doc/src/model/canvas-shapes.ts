import { Result } from 'effect'
import { readAs, documentCanvas, type DocumentCanvas } from '@office/core'
import { presetShape, shapeGeometry, readPlacement, transformIn } from '@office/draw'
import { child, elementsOf, textOf, element, type Element } from '@office/ooxml'
import { emu } from './picture-drawing.ts'
import { firstElement, withoutIds, sameTree } from './tree.ts'

type Shape = DocumentCanvas['nodes'][number]
type Link = DocumentCanvas['connectors'][number]
type Port = Link['from']
const sides = ['top', 'left', 'bottom', 'right'] as const
const preset = (kind: Shape['kind']) => (kind === 'textBox' ? 'rect' : kind)
function end(node: Shape, side: Port['side']) {
  const shape = presetShape(preset(node.kind)),
    { x, y, width, height } = node.box
  if (!shape) return undefined
  const idx = sides.indexOf(side) * (node.kind === 'ellipse' ? 2 : 1)
  const point = shapeGeometry(shape, width, height).connections[idx]
  return point === undefined ? undefined : { id: node.id, idx, x: x + point.x, y: y + point.y }
}
const ink = (hex: string | null) =>
  hex === null ? element('a:noFill') : element('a:solidFill', {}, [element('a:srgbClr', { val: hex })])
const geometry = (name: string) => element('a:prstGeom', { prst: name }, [element('a:avLst')])
const transform = ({ x, y, width, height }: Shape['box'], flipH = false, flipV = false) =>
  element('a:xfrm', { flipH: flipH ? 1 : undefined, flipV: flipV ? 1 : undefined }, [
    element('a:off', { x: emu(x), y: emu(y) }),
    element('a:ext', { cx: emu(width), cy: emu(height) }),
  ])
function line({ id, from, to, colour, arrow }: Link, nodes: ReadonlyMap<number, Shape>) {
  const a = nodes.get(from.node),
    b = nodes.get(to.node)
  if (!a || !b || a === b) return undefined
  const start = end(a, from.side),
    finish = end(b, to.side)
  if (!start || !finish) return undefined
  const dx = finish.x - start.x,
    dy = finish.y - start.y
  if (emu(dx) === 0 && emu(dy) === 0) return undefined
  const box = {
    x: Math.min(start.x, finish.x),
    y: Math.min(start.y, finish.y),
    width: Math.abs(dx),
    height: Math.abs(dy),
  }
  return element('wps:wsp', {}, [
    element('wps:cNvPr', { id, name: 'Connector ' + String(id) }),
    element('wps:cNvCnPr', {}, [
      element('a:stCxn', { id: start.id, idx: start.idx }),
      element('a:endCxn', { id: finish.id, idx: finish.idx }),
    ]),
    element('wps:spPr', {}, [
      transform(box, dx < 0, dy < 0),
      geometry('straightConnector1'),
      element('a:ln', { w: emu(1.5) }, [ink(colour), arrow ? element('a:tailEnd', { type: 'triangle' }) : undefined]),
    ]),
    element('wps:bodyPr'),
  ])
}
function shape({ id, kind, box, text, fill, stroke }: Shape) {
  const run = element('w:r', {}, [element('w:t', { 'xml:space': 'preserve' }, text === '' ? [] : [text])])
  const words = element('w:p', {}, [element('w:pPr', {}, [element('w:jc', { 'w:val': 'center' })]), run])
  return element('wps:wsp', {}, [
    element('wps:cNvPr', { id, name: 'Shape ' + String(id) }),
    element('wps:cNvSpPr', { txBox: kind === 'textBox' ? 1 : undefined }),
    element('wps:spPr', {}, [
      transform(box),
      geometry(preset(kind)),
      ink(fill),
      element('a:ln', { w: emu(1) }, [ink(stroke)]),
    ]),
    element('wps:txbx', {}, [element('w:txbxContent', {}, [words])]),
    element('wps:bodyPr', { anchor: 'ctr', lIns: emu(3), rIns: emu(3), tIns: emu(1), bIns: emu(1) }),
  ])
}
export function nativeCanvas({ nodes, connectors }: DocumentCanvas) {
  const ids = new Set([...nodes, ...connectors].map((n) => n.id))
  if (ids.size !== nodes.length + connectors.length) return undefined
  const byId = new Map(nodes.map((n) => [n.id, n] as const)),
    links: Element[] = []
  for (const edge of connectors) {
    const made = line(edge, byId)
    if (!made) return undefined
    links.push(made)
  }
  return element('wpc:wpc', {}, [...links, ...nodes.map(shape)])
}
const number = (shape: Element) => Number(child(shape, 'wps:cNvPr')?.attributes['id'])
const colour = (look: Element | undefined) => child(child(look, 'a:solidFill'), 'a:srgbClr')?.attributes['val'] ?? null
function nodeOf(shape: Element) {
  const look = child(shape, 'wps:spPr'),
    { x, y, width, height } = readPlacement(transformIn(shape))
  const kind =
    child(shape, 'wps:cNvSpPr')?.attributes['txBox'] === '1' ? 'textBox' : child(look, 'a:prstGeom')?.attributes['prst']
  const title = firstElement(shape, 'w:t')
  return {
    id: number(shape),
    kind,
    box: { x, y, width, height },
    text: title ? textOf(title) : '',
    fill: colour(look),
    stroke: colour(child(look, 'a:ln')),
  }
}
export function canvasOf(root: Element): DocumentCanvas | undefined {
  const all = elementsOf(root)
  if (all.length > 192) return undefined
  const nodes = all.filter((e) => child(e, 'wps:cNvSpPr')).map(nodeOf)
  const port = (e: Element | undefined) => {
    const node = Number(e?.attributes['id']),
      idx = Number(e?.attributes['idx'])
    return { node, side: sides[idx / (nodes.find((n) => n.id === node)?.kind === 'ellipse' ? 2 : 1)] }
  }
  const connectors = all
    .filter((e) => child(e, 'wps:cNvCnPr'))
    .map((e) => {
      const ends = child(e, 'wps:cNvCnPr'),
        stroke = child(child(e, 'wps:spPr'), 'a:ln')
      return {
        id: number(e),
        from: port(child(ends, 'a:stCxn')),
        to: port(child(ends, 'a:endCxn')),
        colour: colour(stroke),
        arrow: child(stroke, 'a:tailEnd')?.attributes['type'] === 'triangle',
      }
    })
  const parsed = readAs(documentCanvas, { nodes, connectors })
  return Result.isSuccess(parsed) && sameTree(withoutIds(root), nativeCanvas(parsed.success))
    ? parsed.success
    : undefined
}
