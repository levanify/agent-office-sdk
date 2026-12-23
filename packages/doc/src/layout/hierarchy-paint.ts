import {
  drawPlainShape,
  drawText,
  layoutText,
  plainParagraph,
  placedIn,
  transformIn,
  rectangle,
  shadeOf,
  type Instruction,
  type Frame,
} from '@office/draw'
import { child, childrenOf, textOf, numberAt, type Element } from '@office/ooxml'
import { storedHierarchy } from '../model/word-hierarchy.ts'
import { fontsOf, type LayoutWork } from './layout-work.ts'
import { pictureAt, themeOf } from './picture.ts'
import type { InlineObject } from './objects.ts'

export function hierarchyPaint(
  ids: Element,
  width: number,
  height: number,
  work: LayoutWork,
): InlineObject | undefined {
  const saved = storedHierarchy(work.doc, work.path, ids)
  const group = child(saved?.drawing.xml, 'dsp:spTree')
  if (!saved || !group) return undefined
  const theme = themeOf(work)
  const notes = new Set(['SmartArt uses its saved drawing. Effects and text spacing may differ from Word.'])
  const note = (why: string) => {
    notes.add(why)
  }
  function words(shape: Element, frame: Frame): readonly Instruction[] {
    const paragraphs = childrenOf(child(shape, 'dsp:txBody'), 'a:p').map((p) =>
      plainParagraph(
        childrenOf(p, 'a:r').map((run) => {
          const look = child(run, 'a:rPr'),
            font = child(look, 'a:latin')
          return {
            text: textOf(child(run, 'a:t')),
            size: Math.min(400, Math.max(1, (numberAt(look, 'sz') ?? 1100) / 100)),
            font: {
              family: font?.attributes['typeface'] ?? theme.body,
              bold: look?.attributes['b'] === '1',
              italic: look?.attributes['i'] === '1',
            },
            colour: shadeOf(child(look, 'a:solidFill'), theme)?.colour ?? '#000000',
          }
        }),
        { align: 'center' },
      ),
    )
    if (paragraphs.length === 0) return []
    const laid = layoutText(paragraphs, { frame, wrap: true, anchor: 'middle' }, fontsOf(work))
    for (const reason of laid.notExact) note(reason)
    return [{ kind: 'clip', path: rectangle(frame.x, frame.y, frame.width, frame.height), inside: drawText(laid) }]
  }
  const inside = drawPlainShape(
    { ...group, name: 'dsp:grpSp' },
    placedIn(transformIn(group), { x: 0, y: 0, width, height }),
    { theme, note, words, picture: (e, where) => pictureAt(e, where, { ...work, path: saved.drawing.path }, note) },
  )
  if (inside.length === 0) return undefined
  return {
    width,
    height,
    notExact: [...notes],
    draw: (x, y) => [{ kind: 'group', matrix: [1, 0, 0, 1, x, y], inside }],
  }
}
