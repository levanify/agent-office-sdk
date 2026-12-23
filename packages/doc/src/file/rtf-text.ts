export const twip = (points: number): number => Math.round(points * 20)
const unicode = (unit: number): string => `\\u${unit > 32_767 ? unit - 65_536 : unit}?`
export function rtfText(text: string): string {
  let out = ''
  for (let i = 0; i < text.length; i++) {
    const sign = text.charAt(i),
      unit = text.charCodeAt(i)
    if (sign === '\t') out += '\\tab '
    else if (sign === '\n') out += '\\line '
    else if (sign === '\\' || sign === '{' || sign === '}') out += `\\${sign}`
    else if (unit >= 32 && unit < 127) out += sign
    else if (unit >= 160) out += unicode(unit)
  }
  return out
}
export const rtfName = (name: string): string => rtfText(name.replaceAll(/[;\p{Cc}]/gu, ' ').trim())
export const hexByte = (value: number): string => value.toString(16).padStart(2, '0')
export class RtfTables {
  readonly #fonts = new Map<string, number>()
  readonly #colours = new Map<string, number>()
  readonly font = (name: string): number => {
    const known = this.#fonts.get(name) ?? this.#fonts.size
    this.#fonts.set(name, known)
    return known
  }
  readonly colour = (colour: string | undefined): number => {
    const found = /^#([0-9a-f]{6})/i.exec(colour ?? '')?.[1]?.toLowerCase()
    if (found === undefined) return 0
    const known = this.#colours.get(found) ?? this.#colours.size + 1
    this.#colours.set(found, known)
    return known
  }
  get fonts(): string {
    const fonts = [...this.#fonts].map(([name, at]) => {
      const charset = /^(symbol|wingdings|webdings)/i.test(name) ? 2 : 0
      return `{\\f${at}\\fnil\\fcharset${charset} ${rtfName(name)};}`
    })
    return `{\\fonttbl${fonts.join('')}}`
  }
  get colours(): string {
    const parts = (hex: string): string => {
      const at = (from: number): number => Number.parseInt(hex.slice(from, from + 2), 16)
      return `\\red${at(0)}\\green${at(2)}\\blue${at(4)};`
    }
    return `{\\colortbl;${[...this.#colours.keys()].map(parts).join('')}}`
  }
}
