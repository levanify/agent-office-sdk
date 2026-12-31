import { oneBy, taking, isRefusal, refuse } from '@office/core'
import { child, element, elementsOf, mapElements, withAttributes, withChildren, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import type { Making } from './making.ts'
import type { PageShape } from './measures.ts'
import { emu, inlinePicture } from './picture-drawing.ts'
import { uploadedPicture } from './picture-size.ts'
import { withWrap } from './picture-wrap.ts'
import { firstElement } from './tree.ts'
import type { Invalid } from './targets.ts'
const opacity = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.01), Schema.isLessThanOrEqualTo(1))
const line = Schema.String.check(Schema.isPattern(/^[^\r\n\t]*\S[^\r\n\t]*$/u))
export const Watermark = taking({
  watermark: Schema.NullOr(
    oneBy('kind', [
      taking({ kind: Schema.Literal('text'), text: line.check(Schema.isMaxLength(48)), opacity }),
      taking({
        kind: Schema.Literal('image'),
        upload: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(400)),
        description: line.check(Schema.isMaxLength(200)),
        opacity,
      }),
    ]),
  ),
})
export type Mark = (typeof Watermark.Type)['watermark']
const name = 'Section watermark'
const uri = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
const amount = (value: number) => Math.round(100000 * value)
function words(text: string, opacity: number, width: number, number: string) {
  const size = Math.max(1, Math.min(56, Math.floor(width / Math.max(text.length, 1))))
  const extent = { cx: emu(width), cy: emu(size * 2) }
  const ink = element('w14:srgbClr', { 'w14:val': '000000' }, [element('w14:alpha', { 'w14:val': amount(opacity) })])
  const props = element('w:rPr', {}, [
    element('w:color', {
      'w:val': Math.round(255 * (1 - opacity))
        .toString(16)
        .padStart(2, '0')
        .repeat(3),
    }),
    element('w:sz', { 'w:val': 2 * size }),
    element('w14:textFill', {}, [element('w14:solidFill', {}, [ink])]),
  ])
  const para = element('w:p', {}, [
    element('w:pPr', {}, [
      element('w:spacing', { 'w:before': 0, 'w:after': 0 }),
      element('w:jc', { 'w:val': 'center' }),
    ]),
    element('w:r', {}, [props, element('w:t', { 'xml:space': 'preserve' }, [text])]),
  ])
  const shape = element('wps:wsp', { 'xmlns:wps': uri }, [
    element('wps:cNvSpPr', { txBox: 1 }),
    element('wps:spPr', {}, [
      element('a:xfrm', {}, [element('a:off', { x: 0, y: 0 }), element('a:ext', extent)]),
      element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')]),
      element('a:noFill'),
      element('a:ln', {}, [element('a:noFill')]),
    ]),
    element('wps:txbx', {}, [element('w:txbxContent', {}, [para])]),
    element('wps:bodyPr', { anchor: 'ctr', lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'none' }),
  ])
  return element('w:drawing', {}, [
    element('wp:inline', {}, [
      element('wp:extent', extent),
      element('wp:docPr', { id: number, name }),
      element('a:graphic', {}, [element('a:graphicData', { uri }, [shape])]),
    ]),
  ])
}
function drawing(making: Making, mark: NonNullable<Mark>, shape: PageShape) {
  const number = making.number()
  if (mark.kind === 'text') return words(mark.text, mark.opacity, shape.width * 0.8, number)
  const file = uploadedPicture(making.context, mark.upload)
  if (isRefusal(file)) return file
  const { width, height, turned } = file
  const sideways = turned % 180 === 90
  const scale =
    (Math.min(shape.width / (sideways ? height : width), shape.height / (sideways ? width : height)) * 2) / 3
  const image = inlinePicture({
    number,
    name,
    description: mark.description,
    relation: making.picture(file),
    width: width * scale,
    height: height * scale,
    turned,
  })
  return mapElements(image, (e) =>
    e.name === 'a:blip' ? withChildren(e, [...e.children, element('a:alphaModFix', { amt: amount(mark.opacity) })]) : e,
  )
}
export function watermarkRun(making: Making, mark: NonNullable<Mark>, shape: PageShape): Element | Invalid {
  const made = drawing(making, mark, shape)
  if (isRefusal(made)) return made
  const anchor = withWrap(made, 'behind')
  if (!anchor) return refuse('invalid', 'The watermark cannot be placed behind the page')
  const placed = mapElements(anchor, (e) => {
    if (e.name === 'wp:positionH' || e.name === 'wp:positionV')
      return element(e.name, { relativeFrom: 'page' }, [element('wp:align', {}, ['center'])])
    if (e.name === 'wp:anchor') return withAttributes(e, { layoutInCell: 0, allowOverlap: 1 })
    return e
  })
  return element('w:r', {}, [placed])
}
export function markKind(run: Element): 'mixed' | 'watermark' | undefined {
  if (run.name !== 'w:r') return undefined
  const content = elementsOf(run).filter((e) => e.name !== 'w:rPr')
  for (const drawing of content) {
    if (drawing.name !== 'w:drawing') continue
    const frames = elementsOf(drawing)
    for (const frame of frames) {
      if (frame.name !== 'wp:anchor' || !['1', 'true'].includes(frame.attributes['behindDoc'] ?? '')) continue
      if (child(frame, 'wp:docPr')?.attributes['name'] === name)
        return content.length === 1 && frames.length === 1 ? 'watermark' : 'mixed'
    }
  }
  return undefined
}
export function watermarkLabel(run: Element): string | undefined {
  if (markKind(run) !== 'watermark') return undefined
  const words = firstElement(run, 'w:t')?.children[0]
  const description = firstElement(run, 'wp:docPr')?.attributes['descr']
  const percent =
    Number(
      firstElement(run, 'w14:alpha')?.attributes['w14:val'] ??
        firstElement(run, 'a:alphaModFix')?.attributes['amt'] ??
        100000,
    ) / 1000
  return 'Watermark: ' + (typeof words === 'string' ? words : (description ?? 'Image')) + ' (' + percent + '%)'
}
