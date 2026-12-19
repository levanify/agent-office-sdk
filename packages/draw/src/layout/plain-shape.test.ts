import { readXml, type Element } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { plainTheme } from '../charts/theme-colours.ts'
import type { Frame, Instruction } from '../model/drawing.ts'
import { placedIn } from './placing.ts'
import { drawPlainShape, transformIn } from './plain-shape.ts'

const solid = (colour: string): string => `<a:solidFill><a:srgbClr val="${colour}"/></a:solidFill>`
const shape = (inside: string, more = ''): Element => readXml(`<x:sp xmlns:x="x" xmlns:a="a"><x:spPr>${inside}</x:spPr>${more}</x:sp>`)
interface Made { readonly instructions: readonly Instruction[]; readonly notes: readonly string[]; readonly frames: readonly Frame[] }
function made(e: Element, frame: Frame = { x: 0, y: 0, width: 100, height: 50 }): Made {
  const notes: string[] = [], frames: Frame[] = []
  const instructions = drawPlainShape(e, placedIn(transformIn(e), frame), { theme: plainTheme(), note: (text) => { notes.push(text) }, words: (_shape, inside) => { frames.push(inside); return [] }, picture: () => [] })
  return { instructions, notes, frames }
}
const insideOf = (all: readonly Instruction[]): readonly Instruction[] => all.flatMap((i) => (i.kind === 'group' ? i.inside : []))

describe('shapes as documents and sheets draw them', () => {
  it('D10 draws a line with both its heads and no fill', () => {
    const { instructions, notes } = made(shape(`<a:prstGeom prst="straightConnector1"/>${solid('FF0000')}<a:ln w="25400">${solid('00FF00')}<a:headEnd type="oval"/><a:tailEnd type="triangle"/></a:ln>`))
    expect(insideOf(instructions).map((i) => (i.kind === 'path' ? [i.fill?.kind === 'solid' ? i.fill.colour : undefined, i.stroke?.width] : []))).toEqual([[undefined, 2], ['#00FF00', undefined], ['#00FF00', undefined]])
    expect(notes).toEqual([])
  })
  it('D10 gives a shape without a fill of its own the fill of its group', () => {
    const group = readXml(`<x:grpSp xmlns:x="x" xmlns:a="a"><x:grpSpPr>${solid('112233')}</x:grpSpPr><x:sp><x:spPr><a:xfrm><a:ext cx="12700" cy="12700"/></a:xfrm><a:grpFill/></x:spPr></x:sp></x:grpSp>`)
    expect(insideOf(made(group).instructions)).toMatchObject([{ kind: 'path', fill: { kind: 'solid', colour: '#112233' } }])
  })
  it('D10 takes a line width from the style when the line says none', () => {
    const widths = ['1', '2', '3'].map((idx) => insideOf(made(shape('', `<x:style><a:lnRef idx="${idx}"><a:schemeClr val="accent1"/></a:lnRef></x:style>`)).instructions).flatMap((i) => (i.kind === 'path' ? [i.stroke?.width] : [])))
    expect(widths).toEqual([[0.5], [1], [1.5]])
  })
  it('D10 says what it draws in a simpler way', () => {
    const { notes } = made(shape('<a:prstGeom prst="nothingKnown"/><a:pattFill prst="pct5"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr></a:pattFill><a:ln cmpd="dbl"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'))
    expect(notes).toEqual(['A shape of an unknown kind is drawn as a rectangle', 'A shape with a pattern is drawn in one colour', 'A double line is drawn as one line'])
    expect(made(shape('<a:blipFill/>')).notes).toEqual(['A shape filled with a picture is drawn without it'])
  })
})
