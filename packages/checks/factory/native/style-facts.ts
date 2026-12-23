import type { PlainElement } from '../../src/engines/plain-xml.ts'
import { attribute, child, children, flag, type Noted, numberOf, setting } from './parts.ts'

const builtIn: ReadonlyMap<number, string> = new Map([
  [0, 'General'],
  [1, '0'],
  [2, '0.00'],
  [3, '#,##0'],
  [4, '#,##0.00'],
  [9, '0%'],
  [10, '0.00%'],
  [11, '0.00E+00'],
  [12, '# ?/?'],
  [13, '# ??/??'],
  [14, 'mm-dd-yy'],
  [15, 'd-mmm-yy'],
  [16, 'd-mmm'],
  [17, 'mmm-yy'],
  [18, 'h:mm AM/PM'],
  [19, 'h:mm:ss AM/PM'],
  [20, 'h:mm'],
  [21, 'h:mm:ss'],
  [22, 'm/d/yy h:mm'],
  [37, '#,##0 ;(#,##0)'],
  [38, '#,##0 ;[Red](#,##0)'],
  [39, '#,##0.00;(#,##0.00)'],
  [40, '#,##0.00;[Red](#,##0.00)'],
  [45, 'mm:ss'],
  [46, '[h]:mm:ss'],
  [47, 'mmss.0'],
  [48, '##0.0E+0'],
  [49, '@'],
])
export function cellColour(element: PlainElement | undefined): string | undefined {
  if (element === undefined) return undefined
  const rgb = attribute(element, 'rgb'),
    theme = attribute(element, 'theme'),
    tint = numberOf(attribute(element, 'tint'))
  const own = rgb !== undefined ? '#' + rgb.slice(-6).toUpperCase() : theme !== undefined ? 'theme ' + theme : undefined
  return own === undefined || tint === undefined || tint === 0 ? own : own + ' tint ' + Math.round(tint * 1000) / 1000
}
const plainHyphens = (format: string): string =>
  format.replace(/"[^"]*"|\\./g, (part) => (part === '\\-' ? '-' : part))

export class Styles {
  readonly #sheet: PlainElement | undefined
  readonly #formats: ReadonlyMap<number, string>
  constructor(sheet: PlainElement | undefined) {
    this.#sheet = sheet
    this.#formats = new Map([
      ...builtIn,
      ...children(child(sheet, 'numFmts'), 'numFmt').map(
        (one) => [Number(attribute(one, 'numFmtId')), plainHyphens(attribute(one, 'formatCode') ?? '')] as const,
      ),
    ])
  }
  say(noted: Noted, place: string, index: string | undefined): void {
    const cell = children(child(this.#sheet, 'cellXfs'), 'xf')[Number(index ?? 0)]
    if (cell === undefined) return
    const part = (list: string, one: string, id: string) =>
      children(child(this.#sheet, list), one)[Number(attribute(cell, id) ?? 0)]
    const font = part('fonts', 'font', 'fontId'),
      fill = child(part('fills', 'fill', 'fillId'), 'patternFill'),
      border = part('borders', 'border', 'borderId'),
      placed = child(cell, 'alignment')
    noted.say(place + ' format', this.#formats.get(Number(attribute(cell, 'numFmtId') ?? 0)))
    for (const [name, says] of [
      ['b', 'bold'],
      ['i', 'italic'],
      ['strike', 'struck'],
    ] as const)
      noted.say(place + ' ' + says, setting(child(font, name)))
    noted.say(
      place + ' underline',
      child(font, 'u') === undefined ? 'none' : (attribute(child(font, 'u'), 'val') ?? 'single'),
    )
    noted.say(place + ' size', numberOf(attribute(child(font, 'sz'), 'val')))
    noted.say(place + ' font', attribute(child(font, 'name'), 'val'))
    noted.say(place + ' colour', cellColour(child(font, 'color')))
    noted.say(
      place + ' fill',
      attribute(fill, 'patternType') === 'solid'
        ? cellColour(child(fill, 'fgColor'))
        : (attribute(fill, 'patternType') ?? 'none'),
    )
    for (const side of ['left', 'right', 'top', 'bottom'])
      noted.say(place + ' ' + side + ' border', attribute(child(border, side), 'style') ?? 'none')
    noted.say(place + ' across', attribute(placed, 'horizontal') ?? 'general')
    noted.say(place + ' down', attribute(placed, 'vertical') ?? 'bottom')
    noted.say(place + ' wrapped', flag(attribute(placed, 'wrapText')))
    noted.say(place + ' turned', numberOf(attribute(placed, 'textRotation')) ?? 0)
    noted.say(place + ' indent', numberOf(attribute(placed, 'indent')) ?? 0)
    noted.say(place + ' shrunk', flag(attribute(placed, 'shrinkToFit')))
    noted.say(place + ' locked', (attribute(child(cell, 'protection'), 'locked') ?? '1') !== '0')
  }
  difference(index: string | undefined): string {
    const one = children(child(this.#sheet, 'dxfs'), 'dxf')[Number(index ?? -1)],
      fill = child(one, 'fill', 'patternFill')
    return [
      cellColour(child(fill, 'bgColor')) ?? cellColour(child(fill, 'fgColor')),
      cellColour(child(one, 'font', 'color')),
    ]
      .filter((its) => its !== undefined)
      .join(' ')
  }
}
