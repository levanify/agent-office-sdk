import { drawText, layoutText, plainParagraph, type Instruction } from '@office/draw'
import type { Atom, Formula, MathStyle } from '../model/equations.ts'
import { fontsOf, type LayoutWork } from './layout-work.ts'
import type { InlineObject } from './objects.ts'
import { themeOf } from './picture.ts'

interface Box {
  readonly width: number
  readonly height: number
  readonly axis: number
  readonly ink: readonly Instruction[]
}
const placed = (box: Box, x: number, y: number): Instruction => ({
  kind: 'group',
  matrix: [1, 0, 0, 1, x, y],
  inside: box.ink,
})
const line = (path: string, size: number): Instruction => ({
  kind: 'path',
  path,
  stroke: { colour: '#000000', width: Math.max(0.45, size / 16) },
})

export function paintEquation(formula: Formula, style: MathStyle, work: LayoutWork): InlineObject {
  const warnings = new Set<string>(['Equation fonts and spacing can differ from Word'])
  const font = { family: themeOf(work).body, bold: false, italic: false }
  function row(values: Formula, size: number): Box {
    const boxes = values.map((atom) => box(atom, size))
    const axis = Math.max(...boxes.map((b) => b.axis))
    const height = axis + Math.max(...boxes.map((b) => b.height - b.axis))
    let width = 0
    const ink = boxes.map((b) => {
      const left = width
      width += b.width
      return placed(b, left, axis - b.axis)
    })
    return { width, height, axis, ink }
  }
  function box(atom: Atom, size: number): Box {
    const smaller = Math.max(5, size * 0.72),
      gap = size * 0.14
    switch (atom.kind) {
      case 'run': {
        const paragraph = plainParagraph([{ text: atom.text, size, font, colour: '#000000' }])
        const laid = layoutText(
          [paragraph],
          { frame: { x: 0, y: 0, width: 100000, height: size * 3 }, wrap: false, anchor: 'top' },
          fontsOf(work),
        )
        for (const reason of laid.notExact) warnings.add(reason)
        return {
          width: laid.width,
          height: laid.height,
          axis: (laid.lines[0]?.line.baseline ?? size) - size * 0.27,
          ink: drawText(laid),
        }
      }
      case 'fraction': {
        const scale = Math.max(5, size * 0.92)
        const top = row(atom.numerator, scale),
          bottom = row(atom.denominator, scale)
        const width = Math.max(top.width, bottom.width) + gap * 2,
          axis = top.height + gap
        return {
          width,
          height: axis + gap + bottom.height,
          axis,
          ink: [
            placed(top, (width - top.width) / 2, 0),
            line('M0 ' + axis + 'L' + width + ' ' + axis, size),
            placed(bottom, (width - bottom.width) / 2, axis + gap),
          ],
        }
      }
      case 'root': {
        const degree = atom.degree ? row(atom.degree, smaller) : undefined
        const argument = row(atom.argument, size)
        const left = Math.max(size * 0.75, (degree?.width ?? 0) + size * 0.45),
          top = Math.max(gap, (degree?.height ?? 0) - argument.height / 3)
        const height = argument.height + top,
          width = left + argument.width + gap
        const path =
          'M' +
          (left - size * 0.72) +
          ' ' +
          (top + argument.height * 0.65) +
          'l' +
          size * 0.16 +
          ' ' +
          -gap +
          'L' +
          (left - size * 0.34) +
          ' ' +
          (height - gap / 2) +
          'L' +
          (left - gap / 2) +
          ' ' +
          (top - gap / 2) +
          'H' +
          width
        return {
          width,
          height,
          axis: top + argument.axis,
          ink: [line(path, size), placed(argument, left, top), ...(degree ? [placed(degree, 0, 0)] : [])],
        }
      }
      case 'script': {
        const base = row(atom.base, size),
          upper = atom.upper ? row(atom.upper, smaller) : undefined,
          lower = atom.lower ? row(atom.lower, smaller) : undefined
        const axis = Math.max(base.axis, upper ? upper.height + gap : 0)
        const height = axis + Math.max(base.height - base.axis, lower ? lower.height + gap : 0)
        return {
          width: base.width + Math.max(upper?.width ?? 0, lower?.width ?? 0),
          height,
          axis,
          ink: [
            placed(base, 0, axis - base.axis),
            ...(upper ? [placed(upper, base.width, axis - gap - upper.height)] : []),
            ...(lower ? [placed(lower, base.width, axis + gap)] : []),
          ],
        }
      }
    }
  }
  const body = row(formula, style === 'display' ? 15 : 11)
  return { width: body.width, height: body.height, notExact: [...warnings], draw: (x, y) => [placed(body, x, y)] }
}
