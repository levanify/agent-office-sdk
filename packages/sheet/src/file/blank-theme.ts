import { element, writeXml, type Element } from '@office/ooxml'
import { officeColours } from './number-formats.data.ts'
import { themeColourNames } from '../model/workbook.ts'

const solid = (...changes: readonly (readonly [string, number])[]): Element => element('a:solidFill', {}, [element('a:schemeClr', { val: 'phClr' }, changes.map(([name, val]) => element(`a:${name}`, { val })))])
const line = (w: number): Element => element('a:ln', { w, cap: 'flat', cmpd: 'sng', algn: 'ctr' }, [solid(), element('a:prstDash', { val: 'solid' }), element('a:miter', { lim: 800000 })])
const face = (name: string, typeface: string): Element => element(name, {}, [element('a:latin', { typeface }), element('a:ea', { typeface: '' }), element('a:cs', { typeface: '' })])
const inOrder = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'] as const
export function blankTheme(colours: readonly string[] = officeColours, major = 'Calibri Light', minor = 'Calibri'): string {
  const colour = (name: (typeof inOrder)[number]): string => (colours[themeColourNames.indexOf(name)] ?? '#000000').slice(1)
  const usual = element('a:effectStyle', {}, [element('a:effectLst')])
  return writeXml(element('a:theme', { 'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main', name: 'Office Theme' }, [
    element('a:themeElements', {}, [
      element('a:clrScheme', { name: 'Office' }, inOrder.map((name) => element(`a:${name}`, {}, [element('a:srgbClr', { val: colour(name) })]))),
      element('a:fontScheme', { name: 'Office' }, [face('a:majorFont', major), face('a:minorFont', minor)]),
      element('a:fmtScheme', { name: 'Office' }, [
        element('a:fillStyleLst', {}, [solid(), solid(['tint', 67000], ['satMod', 105000]), solid(['shade', 94000])]), element('a:lnStyleLst', {}, [line(6350), line(12700), line(19050)]),
        element('a:effectStyleLst', {}, [usual, usual, usual]), element('a:bgFillStyleLst', {}, [solid(), solid(['tint', 95000], ['satMod', 170000]), solid(['shade', 98000])]),
      ]),
    ]),
    element('a:objectDefaults'), element('a:extraClrSchemeLst'),
  ]))
}
