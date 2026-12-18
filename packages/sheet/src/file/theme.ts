import { at, child, elementsOf, localName, type Element } from '@office/ooxml'
import { Theme } from '../model/workbook.ts'
import { officeColours } from './number-formats.data.ts'

const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'] as const
function hexIn(holder: Element | undefined): string | undefined {
  const colour = holder === undefined ? undefined : elementsOf(holder)[0], text = colour === undefined ? undefined : localName(colour.name) === 'sysClr' ? colour.attributes['lastClr'] : colour.attributes['val']
  return text !== undefined && /^[0-9A-Fa-f]{6}$/.test(text) ? `#${text.toUpperCase()}` : undefined
}
export function readTheme(tree: Element | undefined): Theme {
  const colours = at(tree, 'a:themeElements', 'a:clrScheme'), fonts = at(tree, 'a:themeElements', 'a:fontScheme')
  const face = (which: string, fallback: string): string => { const name = at(fonts, which, 'a:latin')?.attributes['typeface']; return name === undefined || name === '' ? fallback : name }
  return Theme.parse({ colours: order.map((name, i) => hexIn(child(colours, `a:${name}`)) ?? officeColours[i] ?? '#000000'), major: face('a:majorFont', 'Calibri Light'), minor: face('a:minorFont', 'Calibri') })
}
export const themeColourNames = order
