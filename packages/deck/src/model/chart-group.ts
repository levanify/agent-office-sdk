import type { Context } from '@office/core'
import type { Element } from '@office/ooxml'
import { newGroup, newPresetShape, newTextBox } from './new-shape.ts'
import { withBody } from './new-slide.ts'
import { plain, type Box, type ShapePosition } from './position.ts'
import { withWholeLook } from './shape-look.ts'
import { everyShape, numberOfShape } from './shape-tree.ts'
import { withParagraphStyle, withTextStyle } from './style-input.ts'
import { newShapeId } from './targets.ts'
import { changeParagraphs, changeRuns, replaceWhole } from './text-body.ts'

export function chartGroup(tree: Element | undefined, context: Context, name: string, position: ShapePosition) {
  const used = new Set(everyShape(tree).map((s) => numberOfShape(s.element))), shapes: Element[] = []
  let number = 1
  const identity = () => {
    do { number++ } while (used.has(String(number)))
    return { id: newShapeId(context), number }
  }
  const part = (title: string, box: Box, fill: string | undefined, text: string, preset = 'rect', colour = fill === undefined ? '#18354A' : '#FFFFFF') => {
    const start = { ...identity(), name: name + ' / ' + title, position: plain(box), description: undefined }
    const shape = fill === undefined ? newTextBox(start) : newPresetShape(start, preset)
    const styled = withWholeLook(shape, { fill: fill ?? 'none', line: 'none', textBox: { anchor: 'middle', fit: 'shrink', wrap: false, inset: { top: 0, bottom: 0, left: 0, right: 0 } } })
    const range = { from: 0, to: text.length }
    shapes.push(withBody(styled, (body) => {
      const written = changeRuns(replaceWhole(body, text), range, (run) => withTextStyle(run, { size: 12, colour, bold: true }))
      return changeParagraphs(written, range, (p) => withParagraphStyle(p, { align: 'centre' }))
    }))
  }
  return { part, group: () => newGroup({ ...identity(), name, position }, shapes) }
}
