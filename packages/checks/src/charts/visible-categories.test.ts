import { openToDraw } from '@office/draw'
import { readXml } from '@office/ooxml'
import { expect, it } from 'vitest'

function group(kind: string, id: number, names: readonly string[]) {
  const points = (data: readonly string[]) => data.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')
  return `<c:${kind}Chart><c:ser><c:idx val="${id}"/><c:order val="${id}"/>
 <c:cat><c:strLit><c:ptCount val="${names.length}"/>${points(names)}</c:strLit></c:cat>
 <c:val><c:numLit><c:ptCount val="${names.length}"/>${points(names.map(() => '22'))}</c:numLit></c:val>
 </c:ser><c:axId val="${id}"/><c:axId val="${id + 1}"/></c:${kind}Chart>`
}
it('H06 prefers the visible category axis in both group orders [cap:TC11]', () => {
  const methods = ['Transactions', 'Peers', 'Trading']
  const bars = group('bar', 3, methods),
    guides = group('line', 1, ['Start', 'End'])
  for (const groups of [bars + guides, guides + bars]) {
    const xml =
      readXml(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea>${groups}
 <c:catAx><c:axId val="1"/><c:delete val="1"/><c:crossAx val="2"/></c:catAx>
 <c:valAx><c:axId val="2"/><c:delete val="1"/><c:crossAx val="1"/></c:valAx>
 <c:catAx><c:axId val="3"/><c:crossAx val="4"/></c:catAx>
 <c:valAx><c:axId val="4"/><c:crossAx val="3"/></c:valAx>
 </c:plotArea></c:chart></c:chartSpace>`)
    const { opened } = openToDraw(xml)
    if (opened.kind === 'kept') throw new Error(opened.why)
    const { plot } = opened.chart.spec
    if (plot.kind !== 'axes') throw new Error('Expected category groups')
    expect(plot.rows.labels.levels[0]).toEqual(methods)
  }
})
