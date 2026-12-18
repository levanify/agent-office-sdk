import { element, type Element } from '@office/ooxml'
import { templateColours, templateFont } from './default-theme.data.ts'
import { namespaces } from './names.ts'

const scheme = (val: string): Element => element('a:solidFill', {}, [element('a:schemeClr', { val })])
export function defaultTheme(): Element {
  const line = (width: number): Element => element('a:ln', { w: width, cap: 'flat', cmpd: 'sng', algn: 'ctr' }, [scheme('phClr'), element('a:prstDash', { val: 'solid' }), element('a:miter', { lim: 800_000 })])
  const font = (name: string): Element => element(name, {}, [element('a:latin', { typeface: templateFont }), element('a:ea', { typeface: '' }), element('a:cs', { typeface: '' })])
  const plain = scheme('phClr'), none = element('a:effectStyle', {}, [element('a:effectLst')])
  const soft = element('a:effectStyle', {}, [element('a:effectLst', {}, [element('a:outerShdw', { blurRad: 50_800, dist: 19_050, dir: 5_400_000, algn: 'ctr', rotWithShape: '0' }, [element('a:srgbClr', { val: '000000' }, [element('a:alpha', { val: 30_000 })])])])])
  return element('a:theme', { 'xmlns:a': namespaces.a, name: 'Calm Finance' }, [
    element('a:themeElements', {}, [
      element('a:clrScheme', { name: 'Calm Finance' }, templateColours.map(([name, val]) => element(`a:${name}`, {}, [element('a:srgbClr', { val })]))),
      element('a:fontScheme', { name: 'Calm Finance' }, [font('a:majorFont'), font('a:minorFont')]),
      element('a:fmtScheme', { name: 'Calm Finance' }, [element('a:fillStyleLst', {}, [plain, plain, plain]), element('a:lnStyleLst', {}, [line(9_525), line(12_700), line(19_050)]), element('a:effectStyleLst', {}, [none, none, soft]), element('a:bgFillStyleLst', {}, [plain, plain, plain])]),
    ]),
    element('a:objectDefaults'), element('a:extraClrSchemeLst'),
  ])
}

