import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, openToDraw, plainTheme } from '@office/draw'
import { readXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'

type Turned = 'neither' | 'values' | 'names' | 'both'
interface Case {
  readonly kind: 'col' | 'bar' | 'line'
  readonly grouping: 'clustered' | 'stacked' | 'percentStacked' | 'standard'
  readonly place: string
  readonly turned?: Turned
  readonly crosses?: number
}
const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
const frame = { x: 0, y: 0, width: 600, height: 400 }
const orientation = (backwards: boolean) =>
  `<c:orientation val="${backwards ? 'maxMin' : 'minMax'}"/><c:max val="60"/><c:min val="-60"/>`
function chart({ kind, grouping, place, turned = 'neither', crosses }: Case, x: number, y: number) {
  const values = [41, 26, -31, -22],
    shown =
      '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>',
    labels = values
      .map(
        (_, i) =>
          `<c:dLbl><c:idx val="${i}"/><c:layout><c:manualLayout><c:x val="${x}"/><c:y val="${y}"/></c:manualLayout></c:layout><c:dLblPos val="${place}"/>${shown}</c:dLbl>`,
      )
      .join(''),
    points = values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join(''),
    group = kind === 'line' ? 'lineChart' : 'barChart',
    names = turned === 'names' || turned === 'both',
    scale = turned === 'values' || turned === 'both'
  return readXml(
    `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:${group}>${kind === 'line' ? '' : `<c:barDir val="${kind}"/>`}<c:grouping val="${grouping}"/><c:ser><c:idx val="0"/><c:order val="0"/><c:dLbls>${labels}<c:dLblPos val="${place}"/>${shown}</c:dLbls><c:val><c:numLit><c:ptCount val="4"/>${points}</c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:${group}><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="${names ? 'maxMin' : 'minMax'}"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="2"/>${crosses === undefined ? '' : `<c:crossesAt val="${crosses}"/>`}</c:catAx><c:valAx><c:axId val="2"/><c:scaling>${orientation(scale)}</c:scaling><c:delete val="1"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
  )
}
function moves(asked: Case) {
  const at = (x: number, y: number) => {
      const { opened } = openToDraw(chart(asked, x, y))
      if (opened.kind === 'kept') throw new Error(opened.why)
      return seenIn(drawChart(opened.chart, frame, fonts, plainTheme()).instructions).texts
    },
    before = at(0, 0),
    after = at(0.05, 0.06)
  return Object.fromEntries(
    ['41', '26', '-31', '-22'].map((value) => {
      const a = before.find((t) => t.text === value),
        b = after.find((t) => t.text === value)
      if (a === undefined || b === undefined) throw new Error('No label ' + value)
      const across = Math.round(b.x - a.x),
        down = Math.round(b.y - a.y)
      return [
        value,
        `${across === 30 ? 'right' : across === -30 ? 'left' : across} ${down === 24 ? 'down' : down === -24 ? 'up' : down}`,
      ]
    }),
  )
}
const all = (above: string, below: string) => ({ '41': above, '26': above, '-31': below, '-22': below })

it('H14 moves the labels of columns as PowerPoint does, also on reversed axes [cap:TC11]', () => {
  const seen = {
    neither: all('right down', 'right up'),
    values: all('right up', 'right down'),
    names: all('left down', 'left up'),
    both: all('left up', 'left down'),
  }
  for (const turned of ['neither', 'values', 'names', 'both'] as const)
    for (const [grouping, place] of [
      ['clustered', 'outEnd'],
      ['clustered', 'ctr'],
      ['clustered', 'inBase'],
      ['stacked', 'ctr'],
      ['stacked', 'inEnd'],
      ['percentStacked', 'ctr'],
    ] as const)
      expect([turned, grouping, place, moves({ kind: 'col', grouping, place, turned })]).toEqual([
        turned,
        grouping,
        place,
        seen[turned],
      ])
})
it('H14 moves the labels of horizontal bars as PowerPoint does, also on reversed axes [cap:TC11]', () => {
  const seen = {
    neither: all('right down', 'left down'),
    values: all('left down', 'right down'),
    names: all('right up', 'left up'),
    both: all('left up', 'right up'),
  }
  for (const turned of ['neither', 'values', 'names', 'both'] as const)
    for (const place of ['outEnd', 'ctr', 'inEnd', 'inBase'])
      expect([turned, place, moves({ kind: 'bar', grouping: 'clustered', place, turned })]).toEqual([
        turned,
        place,
        seen[turned],
      ])
})
it('H14 mirrors stacked horizontal bars below zero up and down, as PowerPoint does [cap:TC11]', () => {
  const seen = {
    neither: all('right down', 'right up'),
    values: all('left down', 'left up'),
    names: all('right up', 'right down'),
    both: all('left up', 'left down'),
  }
  for (const turned of ['neither', 'values', 'names', 'both'] as const)
    for (const [grouping, place] of [
      ['stacked', 'ctr'],
      ['stacked', 'inEnd'],
      ['stacked', 'inBase'],
      ['percentStacked', 'ctr'],
    ] as const)
      expect([turned, grouping, place, moves({ kind: 'bar', grouping, place, turned })]).toEqual([
        turned,
        grouping,
        place,
        seen[turned],
      ])
})
it('H14 follows the side of the axis on which a bar stands, not the sign of its value [cap:TC11]', () => {
  const column = { kind: 'col', grouping: 'clustered', place: 'outEnd' } as const,
    bar = { kind: 'bar', grouping: 'clustered', place: 'outEnd' } as const
  expect(moves({ ...column, crosses: 33 })).toEqual({ ...all('right up', 'right up'), '41': 'right down' })
  expect(moves({ ...column, crosses: -27 })).toEqual({ ...all('right down', 'right down'), '-31': 'right up' })
  expect(moves({ ...bar, crosses: 33 })).toEqual({ ...all('left down', 'left down'), '41': 'right down' })
  expect(moves({ ...bar, crosses: -27 })).toEqual({ ...all('right down', 'right down'), '-31': 'left down' })
})
it('H14 never mirrors the moved labels of a line, whatever the axes do [cap:TC11]', () => {
  for (const turned of ['neither', 'values', 'names', 'both'] as const)
    expect([turned, moves({ kind: 'line', grouping: 'standard', place: 't', turned })]).toEqual([
      turned,
      all('right down', 'right down'),
    ])
})
