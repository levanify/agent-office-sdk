import type { Borders, CellStyle, Colour, Line } from '../model/style.ts'

const lines = { none: undefined, thin: '.5pt solid', medium: '1pt solid', thick: '1.5pt solid', dashed: '.5pt dashed', dotted: '.5pt dotted', double: '2pt double', hair: '.5pt dotted', mediumDashed: '1pt dashed', dashDot: '.5pt dashed', mediumDashDot: '1pt dashed', dashDotDot: '.5pt dashed', mediumDashDotDot: '1pt dashed', slantDashDot: '1pt dashed' } as const
const sides = ['top', 'right', 'bottom', 'left'] as const
export function cssOfStyle({ font, fill, alignment, borders }: CellStyle, colour: (colour: Colour | undefined) => string | undefined): string {
  const css = [`font-family:'${font.name}'`, `font-size:${font.size}pt`], decorated = [font.underline === 'none' ? '' : 'underline', font.strike ? 'line-through' : ''].filter((d) => d !== '').join(' '), ink = colour(font.colour), paper = fill.pattern === 'solid' ? colour(fill.colour) : undefined
  if (font.bold) css.push('font-weight:700')
  if (font.italic) css.push('font-style:italic')
  if (decorated !== '') css.push(`text-decoration:${decorated}`)
  if (ink !== undefined) css.push(`color:${ink}`)
  if (paper !== undefined) css.push(`background-color:${paper}`)
  if (alignment.across === 'left' || alignment.across === 'center' || alignment.across === 'right') css.push(`text-align:${alignment.across}`)
  css.push(`vertical-align:${alignment.down === 'center' ? 'middle' : alignment.down === 'top' ? 'top' : 'bottom'}`, `white-space:${alignment.wrap ? 'normal' : 'nowrap'}`)
  for (const side of sides) { const line = borders[side], look = line === undefined ? undefined : lines[line.kind]; if (look !== undefined) css.push(`border-${side}:${look} ${colour(line?.colour) ?? '#000000'}`) }
  return `${css.join(';')};`
}
const names: ReadonlyMap<string, string> = new Map([['black', '#000000'], ['white', '#FFFFFF'], ['red', '#FF0000'], ['blue', '#0000FF'], ['green', '#008000'], ['yellow', '#FFFF00'], ['gray', '#808080'], ['grey', '#808080'], ['orange', '#FFA500'], ['purple', '#800080'], ['navy', '#000080'], ['maroon', '#800000'], ['silver', '#C0C0C0'], ['windowtext', '#000000']])
export function hexOf(colour: string | undefined): string | undefined {
  const text = colour?.trim().toLowerCase() ?? '', rgb = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)/.exec(text), short = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(text)
  if (/^#[0-9a-f]{6}$/.test(text)) return text.toUpperCase()
  if (short !== null) return `#${short.slice(1).map((d) => d + d).join('')}`.toUpperCase()
  if (rgb !== null) return `#${rgb.slice(1, 4).map((d) => Math.min(255, Number(d)).toString(16).padStart(2, '0')).join('')}`.toUpperCase()
  return names.get(text)
}
function lineOf(text: string | undefined): { readonly kind: Line['kind']; readonly colour?: string } | undefined {
  if (text === undefined || /\bnone\b|^0/.test(text.trim())) return undefined
  const points = /(?<![\d.])([\d.]+)\s*(pt|px)?/.exec(text), width = Number(points?.[1] ?? 1) * (points?.[2] === 'px' ? 0.75 : 1), found = /#[0-9a-f]{3,6}\b|rgba?\([^)]*\)|\b(?:black|white|red|blue|green|gray|grey|windowtext)\b/i.exec(text)?.[0], rgb = hexOf(found)
  const kind = /double/.test(text) ? 'double' : /dashed/.test(text) ? (width >= 1 ? 'mediumDashed' : 'dashed') : /dotted/.test(text) ? 'dotted' : width >= 1.5 ? 'thick' : width >= 1 ? 'medium' : 'thin'
  return rgb === undefined ? { kind } : { kind, colour: rgb }
}
export function changeOfCss(css: ReadonlyMap<string, string>): Readonly<Record<string, unknown>> {
  const font: Record<string, unknown> = {}, alignment: Record<string, unknown> = {}, borders: { -readonly [Side in keyof Borders]: unknown } = {}, change: Record<string, unknown> = {}, weight = css.get('font-weight'), line = `${css.get('text-decoration') ?? ''} ${css.get('text-decoration-line') ?? ''}`, size = /(?<![\d.])([\d.]+)\s*(pt|px)/.exec(css.get('font-size') ?? '')
  if (weight !== undefined && (weight === 'bold' || Number(weight) >= 600)) font['bold'] = true
  if (css.get('font-style') === 'italic') font['italic'] = true
  if (/underline/.test(line)) font['underline'] = 'single'
  if (/line-through/.test(line)) font['strike'] = true
  const ink = hexOf(css.get('color')), paper = hexOf(css.get('background-color')), across = css.get('text-align'), down = css.get('vertical-align'), format = css.get('mso-number-format'), family = css.get('font-family')?.split(',')[0]?.replace(/["']/g, '').trim()
  if (ink !== undefined && ink !== '#000000') font['colour'] = ink
  if (size !== null) font['size'] = Math.round(Number(size[1]) * (size[2] === 'px' ? 0.75 : 1) * 2) / 2
  if (family !== undefined && family !== '') font['name'] = family
  if (across === 'left' || across === 'center' || across === 'right') alignment['across'] = across === 'center' ? 'centre' : across
  if (down === 'top' || down === 'middle') alignment['down'] = down
  for (const side of sides) { const found = lineOf(css.get(`border-${side}`)); if (found !== undefined) borders[side] = found }
  if (Object.keys(font).length > 0) change['font'] = font
  if (Object.keys(alignment).length > 0) change['alignment'] = alignment
  if (Object.keys(borders).length > 0) change['borders'] = borders
  if (paper !== undefined && paper !== '#FFFFFF') change['fill'] = paper
  if (format !== undefined) { const code = formatOfMso(format); if (code !== undefined) change['numberFormat'] = code }
  return change
}
function formatOfMso(text: string): string | undefined {
  const code = text.trim().replace(/^["']|["']$/g, '').replace(/\\0022/g, '"').replace(/\\([0-9a-f]{4})/gi, (_, hex: string) => String.fromCharCode(Number.parseInt(hex, 16))).replace(/\\(.)/g, '$1').trim()
  return code === '' || /^general$/i.test(code) ? undefined : code === 'Standard' ? '#,##0.00' : code === 'Percent' ? '0.00%' : code === 'Short Date' ? 'm/d/yyyy' : code === 'Fixed' ? '0.00' : code
}
