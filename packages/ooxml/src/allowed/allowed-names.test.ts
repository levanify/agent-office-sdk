import { describe, expect, it } from 'vitest'
import { readXml } from '../xml/read.ts'
import { writeXml } from '../xml/write.ts'
import { AllowedNames } from './allowed-names.ts'
import {
  chartDecisions,
  chartStyleDecisions,
  diagramDecisions,
  drawingDecisions,
  newChartDecisions,
} from './drawing-names.ts'

const a = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  names = new AllowedNames([chartDecisions, chartStyleDecisions, newChartDecisions, diagramDecisions, drawingDecisions])
const left = (xml: string): string => {
  const e = names.clean(readXml(xml))
  return e === undefined ? '' : writeXml(e, false)
}

describe('the names a copy for others may hold', () => {
  it('P11 has a decision for every element and every open text of drawings, charts and diagrams', () => {
    expect(
      names.undecided([
        'a',
        'pic',
        'a14',
        'a15',
        'a16',
        'asvg',
        'adec',
        'a1611',
        'ahyp',
        'thm15',
        'c',
        'cdr',
        'c14',
        'c15',
        'c16',
        'c16r3',
        'cs',
        'cx',
        'dgm',
        'dsp',
      ]),
    ).toEqual([])
  })
  it('P11 says which names still need a decision', () => {
    expect(
      new AllowedNames([
        { copied: 'pic:pic pic:cNvPr pic:strange', leftOut: 'pic:spPr pic:pic', texts: { name: 'as it stands' } },
      ]).undecided(['pic']),
    ).toEqual([
      'pic:blipFill',
      'pic:cNvPicPr',
      'pic:cNvPr/descr',
      'pic:cNvPr/title',
      'pic:nvPicPr',
      'pic:pic is copied and left out',
      'pic:strange is not in the schema',
    ])
  })
  it('P11 keeps only values that fit what the schema says', () => {
    expect(
      left(
        `<a:ln ${a} w="12700" cap="rnd" SECRET="1" a:more="2"><a:prstDash val="dash"/><a:headEnd type="SECRET" w="med"/>SECRET<a:secret>SECRET</a:secret></a:ln>`,
      ),
    ).toBe(`<a:ln ${a} w="12700" cap="rnd"><a:prstDash val="dash"/><a:headEnd w="med"/></a:ln>`)
  })
  it('P11 leaves out a setting whose value may not go out, so that it never turns into its opposite', () => {
    const w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
      settings = new AllowedNames([{ copied: 'w:trPr w:cantSplit w:color', leftOut: '', texts: {} }])
    const of = (xml: string): string => writeXml(settings.clean(readXml(xml)) ?? readXml('<none/>'), false)
    expect(of(`<w:trPr ${w}><w:cantSplit w:val="0"/><w:cantSplit w:val="SECRET"/><w:cantSplit/></w:trPr>`)).toBe(
      `<w:trPr ${w}><w:cantSplit w:val="0"/><w:cantSplit/></w:trPr>`,
    )
    for (const side of ['left', 'right', 'start', 'end'])
      expect(
        new AllowedNames([{ copied: 'w:lvlJc', leftOut: '', texts: {} }]).clean(
          readXml(`<w:lvlJc ${w} w:val="${side}"/>`),
        )?.attributes['w:val'],
      ).toBe(side)
    expect(left(`<a:srgbClr ${a} val="FF0000"><a:lumMod val="15%"/><a:lumOff val="SECRET"/></a:srgbClr>`)).toBe(
      `<a:srgbClr ${a} val="FF0000"><a:lumMod val="15%"/></a:srgbClr>`,
    )
  })
  it('P11 keeps no names, links and addresses that only the file says', () => {
    expect(
      left(`<a:theme ${a} xmlns:z="urn:SECRET" name="SECRET"><a:blip r:link="SECRET" r:embed="rId1"/><z:a/></a:theme>`),
    ).toBe(`<a:theme ${a} name="Theme"><a:blip r:embed="rId1"/></a:theme>`)
    expect(
      left(
        '<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:f>\'SECRET plan\'!$B$2:$B$9</c:f><c:v>12</c:v></c:ser>',
      ),
    ).toContain('<c:f>Sheet1!$B$2:$B$9</c:f><c:v>12</c:v>')
  })
  it('P11 keeps the colours of a style part of a chart, and no words that only the file says [cap:SH-55]', () => {
    const cs = `xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" ${a}`,
      colours = '<a:schemeClr val="accent1"/><cs:variation><a:lumMod val="60000"/></cs:variation>'
    expect(
      left(
        `<cs:colorStyle ${cs} meth="cycle" id="10" note="SECRET">${colours}<cs:extLst>SECRET</cs:extLst></cs:colorStyle>`,
      ),
    ).toBe(`<cs:colorStyle ${cs} meth="cycle" id="10">${colours}</cs:colorStyle>`)
    expect(left(`<cs:title ${cs} mods="SECRET-1"><cs:lnRef idx="0"/></cs:title>`)).toBe(
      `<cs:title ${cs}><cs:lnRef idx="0"/></cs:title>`,
    )
  })
  it('P11 gives back the same tree when there is nothing to leave out', () => {
    const tree = readXml(
      `<a:p ${a}><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1200"/><a:t>Words</a:t></a:r></a:p>`,
    )
    expect(names.clean(tree)).toBe(tree)
  })
})
