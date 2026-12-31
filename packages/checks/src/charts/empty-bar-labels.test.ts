import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, openToDraw, plainTheme } from '@office/draw'
import { readXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'

const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
const orientation = (backwards: boolean) => `<c:orientation val="${backwards ? 'maxMin' : 'minMax'}"/>`
function label(direction: 'col' | 'bar', grouping: string, scale: boolean, names: boolean, x: number, y: number) {
  const place = grouping === 'clustered' ? 'outEnd' : 'ctr',
    xml = readXml(
      `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="${direction}"/><c:grouping val="${grouping}"/><c:ser><c:idx val="0"/><c:order val="0"/><c:dLbls><c:dLbl><c:idx val="1"/><c:layout><c:manualLayout><c:x val="${x}"/><c:y val="${y}"/></c:manualLayout></c:layout><c:dLblPos val="${place}"/><c:showVal val="1"/></c:dLbl></c:dLbls><c:val><c:numLit><c:ptCount val="3"/><c:pt idx="0"><c:v>41</c:v></c:pt><c:pt idx="1"><c:v>0</c:v></c:pt><c:pt idx="2"><c:v>-31</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling>${orientation(names)}</c:scaling><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling>${orientation(scale)}<c:max val="60"/><c:min val="-60"/></c:scaling><c:delete val="1"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
    ),
    { opened } = openToDraw(xml)
  if (opened.kind === 'kept') throw new Error(opened.why)
  const drawn = drawChart(opened.chart, { x: 0, y: 0, width: 600, height: 400 }, fonts, plainTheme()),
    found = seenIn(drawn.instructions).texts.find((t) => t.text === '0')
  if (found === undefined) throw new Error('No label')
  return found
}
it('H14 mirrors the moved label of a zero only where the names are reversed, as PowerPoint does [cap:TC11]', () => {
  for (const direction of ['col', 'bar'] as const)
    for (const grouping of ['clustered', 'stacked'])
      for (const scale of [false, true])
        for (const names of [false, true]) {
          const before = label(direction, grouping, scale, names, 0, 0),
            after = label(direction, grouping, scale, names, 0.05, 0.06),
            moved = [Math.round(after.x - before.x), Math.round(after.y - before.y)],
            turned = direction === 'col' ? [-30, 24] : [30, -24]
          expect([direction, grouping, scale, names, moved]).toEqual([
            direction,
            grouping,
            scale,
            names,
            names ? turned : [30, 24],
          ])
        }
})
