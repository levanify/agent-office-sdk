import { type RawEdit } from '@office/core'
import { attribute, child, everyElement, readXml, type Element } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { digitOf } from '../../model/column-width.ts'
import { Grid } from '../../model/sheet-grid.ts'
import {
  atNine,
  calculated,
  contextOf,
  done,
  faultsOf,
  openSheet,
  type OpenSheet,
} from '../../changing/on-the-rich-workbook.ts'

const rich = calculated()
function make(edits: readonly RawEdit[]): OpenSheet {
  const file = openSheet(rich)
  for (const [i, edit] of edits.entries()) done(file.request([edit], contextOf('u_1', `n${i}`), atNine))
  return file
}
function treeOf(file: OpenSheet, name: string): Element | undefined {
  const drawing = file.reader.sheetNamed('Revenue')?.parts.drawings.find((d) => d.name === name)
  return drawing?.kept === undefined ? undefined : readXml(drawing.kept)
}
const item = (tree: Element | undefined, name: string): Element | undefined =>
  tree === undefined ? undefined : [...everyElement(tree)].find((e) => e.name === name)
const refusal = (edit: RawEdit): string => {
  const made = openSheet(rich).request([edit], contextOf(), atNine)
  return 'refusal' in made ? made.refusal.message : 'done'
}

describe('the look of a shape', () => {
  const star = {
    edit: 'addShape',
    kind: 'star5',
    at: 'Revenue!H2',
    name: 'Star',
    text: 'Best',
    look: {
      fill: { theme: 'accent2', lighter: 0.4 },
      line: '#075985',
      lineWidth: 2,
      dash: 'dash',
      font: { size: 14, bold: true, colour: '#0F172A' },
      across: 'left',
      down: 'top',
      turn: 15,
      adjust: { adj: 30000 },
    },
  }
  it('S28 draws any shape of Excel with its own colours, outline, text and turn', () => {
    const file = make([star]),
      tree = treeOf(file, 'Star'),
      look = item(tree, 'xdr:spPr')
    expect(attribute(child(look, 'a:prstGeom'), 'prst')).toBe('star5')
    expect(attribute(item(tree, 'a:gd'), 'fmla')).toBe('val 30000')
    expect(attribute(child(look, 'a:xfrm'), 'rot')).toBe('900000')
    expect(attribute(child(child(look, 'a:solidFill'), 'a:schemeClr'), 'val')).toBe('accent2')
    expect(attribute(child(look, 'a:ln'), 'w')).toBe('25400')
    expect(attribute(item(tree, 'a:rPr'), 'sz')).toBe('1400')
    expect(attribute(item(tree, 'a:pPr'), 'algn')).toBe('l')
    expect(attribute(item(tree, 'a:bodyPr'), 'anchor')).toBe('t')
    expect(faultsOf(file)).toEqual([])
  })
  it('S28 changes the look later, and new words keep the look of the old ones', () => {
    const file = make([
        star,
        {
          edit: 'placeOnSheet',
          shape: 'Revenue!Star',
          text: 'One\nTwo',
          look: {
            fill: {
              stops: [
                { at: 0, colour: '#38BDF8' },
                { at: 1, colour: '#99F6E4' },
              ],
              angle: 45,
            },
          },
        },
      ]),
      tree = treeOf(file, 'Star')
    expect(attribute(item(tree, 'a:lin'), 'ang')).toBe('2700000')
    expect(attribute(item(tree, 'a:prstDash'), 'val')).toBe('dash')
    const runs = tree === undefined ? [] : [...everyElement(tree)].filter((e) => e.name === 'a:rPr')
    expect(runs.map((e) => attribute(e, 'sz'))).toEqual(['1400', '1400'])
    expect(faultsOf(file)).toEqual([])
  })
  it('S28 turns text inside a shape, sets its margins and leaves it on one line', () => {
    const box = { edit: 'addShape', kind: 'rect', at: 'Revenue!H2', name: 'Label', text: 'Leaf atlas' },
      settings = (look: Readonly<Record<string, unknown>>) =>
        item(treeOf(make([{ ...box, look }]), 'Label'), 'a:bodyPr')
    const own = settings({ words: 'down', wrap: false, margins: { left: 24, top: 6 } })
    expect(attribute(own, 'vert')).toBe('vert')
    expect(attribute(own, 'wrap')).toBe('none')
    expect(attribute(own, 'lIns')).toBe('304800')
    expect(attribute(own, 'tIns')).toBe('76200')
    expect(attribute(own, 'anchor')).toBe('ctr')
    expect(attribute(settings({ words: 'up' }), 'vert')).toBe('vert270')
    expect(faultsOf(make([{ ...box, look: { words: 'down', wrap: false, margins: { left: 24 } } }]))).toEqual([])
  })
  it('S28 says so when a kind is not known', () => {
    expect(refusal({ edit: 'addShape', kind: 'blob', at: 'Revenue!H2' })).toContain('There is no shape of that kind')
  })
})
describe('lines between shapes', () => {
  const boxes = [
    { edit: 'addShape', kind: 'rect', at: 'Revenue!H2', name: 'A' },
    { edit: 'addShape', kind: 'hexagon', at: 'Revenue!K12', name: 'B' },
  ]
  const joined = (more: Readonly<Record<string, unknown>>): OpenSheet =>
    make([...boxes, { edit: 'addShape', kind: 'connector', from: 'Revenue!A', to: 'Revenue!B', name: 'Line', ...more }])
  it.each([
    ['straight', 'right', 'left', 'straightConnector1'],
    ['elbow', 'right', 'left', 'bentConnector3'],
    ['elbow', 'bottom', 'top', 'bentConnector3'],
    ['elbow', 'bottom', 'left', 'bentConnector2'],
    ['curved', 'right', 'top', 'curvedConnector2'],
  ])('S28 draws a %s line from %s to %s', (route, fromSide, toSide, preset) => {
    const file = joined({ route, fromSide, toSide, look: { line: '#B45309', startArrow: 'oval', endArrow: 'none' } }),
      tree = treeOf(file, 'Line')
    expect(attribute(item(tree, 'a:prstGeom'), 'prst')).toBe(preset)
    expect(attribute(item(tree, 'a:headEnd'), 'type')).toBe('oval')
    expect(item(tree, 'a:tailEnd')).toBeUndefined()
    expect(faultsOf(file)).toEqual([])
  })
  it('S28 takes the line along when a shape moves', () => {
    const file = joined({ route: 'elbow', fromSide: 'right', toSide: 'right' }),
      bend = (): string | undefined => attribute(item(treeOf(file, 'Line'), 'a:gd'), 'fmla'),
      before = bend()
    done(file.request([{ edit: 'placeOnSheet', shape: 'Revenue!B', at: 'Revenue!P20' }], contextOf('u_1', 'z'), atNine))
    expect(before).toBeDefined()
    expect(bend()).not.toBe(before)
  })
  it('S28 draws a line that is exactly upright, and refuses a shape without a width', () => {
    const upright = { edit: 'addShape', kind: 'line', at: 'Revenue!H2', width: 0, height: 200, name: 'Rule' } as const,
      file = make([upright])
    const drawing = file.reader.sheetNamed('Revenue')?.parts.drawings.find((d) => d.name === 'Rule')
    expect([drawing?.anchor.width, drawing?.anchor.height]).toEqual([0, 200 * 12_700])
    expect(faultsOf(file)).toEqual([])
    expect(() => make([{ ...upright, kind: 'rect' }])).toThrow()
    expect(() => make([{ ...upright, height: 0 }])).toThrow()
  })
  it('S28 draws a line that joins nothing', () => {
    const file = make([{ edit: 'addShape', kind: 'line', at: 'Revenue!H2', width: 200, height: 20, name: 'Rule' }])
    expect(item(treeOf(file, 'Rule'), 'xdr:cxnSp')).toBeDefined()
    expect(faultsOf(file)).toEqual([])
  })
})
it('S28 keeps a shape as far right and down as it was asked, past the end of its cell', () => {
  const anchors = [{}, { right: 300, down: 100 }].map((offset, i) => {
    const file = make([{ edit: 'addShape', kind: 'rect', at: 'Revenue!B2', name: `Far ${i}`, ...offset }]),
      sheet = file.reader.sheetNamed('Revenue'),
      drawing = sheet?.parts.drawings.find((d) => d.name === `Far ${i}`)
    if (sheet === undefined || drawing === undefined) throw new Error('There is no shape')
    const point = new Grid(sheet, digitOf(file.reader.style(0).font)).pointOf(drawing.anchor.from)
    if (point === undefined) throw new Error('The shape has no place')
    return point
  })
  const [near, far] = anchors
  expect((far?.x ?? 0) - (near?.x ?? 0)).toBe(300 * 12_700)
  expect((far?.y ?? 0) - (near?.y ?? 0)).toBe(100 * 12_700)
})
it('S06 inserts as many rows and columns as are named', () => {
  const count = (edit: RawEdit): readonly (number | undefined)[] => {
    const sheet = make([edit]).reader.sheetNamed('Revenue')
    return [sheet?.used.rows, sheet?.used.columns]
  }
  const [rows = 0, columns = 0] = count({ edit: 'insertRows', before: 'Revenue!3' })
  expect(count({ edit: 'insertRows', before: 'Revenue!3:5' })).toEqual([rows + 2, columns])
  expect(count({ edit: 'insertRows', before: 'Revenue!3:5', count: 1 })).toEqual([rows, columns])
  expect(count({ edit: 'insertColumns', before: 'Revenue!B:C' })).toEqual([rows - 1, columns + 2])
})
