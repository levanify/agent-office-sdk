import { Result } from 'effect'
import { isHiddenObject } from '@office/draw'
import { readAs, isRefusal, drawingText, type DocumentCanvas } from '@office/core'
import {
  child,
  elementsOf,
  everyElement,
  element,
  withAttributes,
  withChildren,
  mapElements,
  textOf,
  type Element,
} from '@office/ooxml'
import { canvasOf, nativeCanvas } from './canvas-shapes.ts'
import type { DocReader } from './doc.ts'
import { firstElement } from './tree.ts'
import { emu } from './picture-drawing.ts'
import { drawingAt } from './picture-tree.ts'

const uri = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas'
const dataOf = (drawing: Element) => firstElement(drawing, 'a:graphicData')
const axis = (name: string, relativeFrom: string) =>
  element(name, { relativeFrom }, [element('wp:posOffset', {}, ['0'])])
export function canvasFrame(canvas: DocumentCanvas, available: { readonly width: number; readonly height: number }) {
  const width = Math.max(...canvas.nodes.map((s) => s.box.x + s.box.width)),
    height = Math.max(...canvas.nodes.map((s) => s.box.y + s.box.height))
  const graph = nativeCanvas(canvas)
  if (!graph || width > available.width || height + 4 > available.height) return undefined
  return { graph, extent: { cx: emu(width), cy: emu(height) } }
}
type Frame = NonNullable<ReturnType<typeof canvasFrame>>
export function canvasRun({ graph, extent }: Frame, number: string) {
  const data = element('a:graphicData', { uri }, [graph])
  const frame = element(
    'wp:anchor',
    {
      distT: 0,
      distB: emu(4),
      distL: 0,
      distR: 0,
      simplePos: 0,
      relativeHeight: 0,
      behindDoc: 0,
      locked: 0,
      layoutInCell: 1,
      allowOverlap: 0,
    },
    [
      element('wp:simplePos', { x: 0, y: 0 }),
      axis('wp:positionH', 'column'),
      axis('wp:positionV', 'paragraph'),
      element('wp:extent', extent),
      element('wp:wrapTopAndBottom'),
      element('wp:docPr', { id: number, name: 'Drawing', descr: 'Drawing canvas' }),
      element('wp:cNvGraphicFramePr'),
      element('a:graphic', {}, [data]),
    ],
  )
  return element('w:r', {}, [element('w:drawing', {}, [frame])])
}
export function changedCanvas(drawing: Element, { graph, extent }: Frame): Element | undefined {
  const before = child(dataOf(drawing), 'wpc:wpc')
  if (!before || canvasOf(before) === undefined) return undefined
  return mapElements(drawing, (e) => (e === before ? graph : e.name === 'wp:extent' ? withAttributes(e, extent) : e))
}
function only(parent: Element | undefined, name: string, allowed?: string): Element | undefined {
  if (!parent) return undefined
  const children = elementsOf(parent).filter((e) => e.name !== allowed)
  return children.length === 1 && children[0]?.name === name ? children[0] : undefined
}
function editableWord(drawing: Element) {
  const shape = child(dataOf(drawing), 'wps:wsp')
  if (!shape || isHiddenObject(shape) || child(shape, 'wps:linkedTxbx')) return undefined
  const box = child(shape, 'wps:txbx')
  if (!box || box.attributes['id'] !== undefined) return undefined
  const paragraph = only(only(box, 'w:txbxContent'), 'w:p'),
    run = only(paragraph, 'w:r', 'w:pPr')
  const word = only(run, 'w:t', 'w:rPr')
  if (!word || elementsOf(word).length > 0) return undefined
  if (
    [...everyElement(box)].some((e) =>
      ['w:vanish', 'w:specVanish', 'w:webHidden', 'w:rPrChange', 'w:pPrChange'].includes(e.name),
    )
  )
    return undefined
  return word
}
export function changeBoxWords(drawing: Element, text: string): Element | undefined {
  const word = editableWord(drawing)
  if (!word) return undefined
  return mapElements(drawing, (e) =>
    e === word ? withChildren(withAttributes(e, { 'xml:space': 'preserve' }), [text]) : e,
  )
}
export function drawingDetails(doc: DocReader, at: string) {
  const found = drawingAt(doc, at)
  if (isRefusal(found) || isHiddenObject(found.drawing)) return undefined
  const { id: paragraph, drawing } = found,
    frame = child(dataOf(drawing), 'wpc:wpc')
  if (frame) {
    const canvas = canvasOf(frame)
    return canvas === undefined ? undefined : { kind: 'canvas' as const, paragraph, canvas }
  }
  const word = editableWord(drawing)
  if (!word) return undefined
  const text = textOf(word)
  return Result.isSuccess(readAs(drawingText, text)) ? { kind: 'textBox' as const, paragraph, text } : undefined
}
export function hasUnsupportedBoxes(story: Element): boolean {
  const supported = new Set<Element>()
  for (const e of everyElement(story)) {
    if (e.name === 'w:drawing') {
      const canvas = child(dataOf(e), 'wpc:wpc')
      if (canvas !== undefined && canvasOf(canvas) !== undefined) {
        for (const box of everyElement(canvas)) if (box.name === 'wps:txbx') supported.add(box)
      } else if (editableWord(e)) {
        const box = child(child(dataOf(e), 'wps:wsp'), 'wps:txbx')
        if (box) supported.add(box)
      }
    }
    if (e.name === 'wps:txbx' && !supported.has(e)) return true
  }
  return false
}
