export const readEscaped = (text: string): string => (text.includes('_x') ? text.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) => String.fromCharCode(Number.parseInt(hex, 16))) : text)

const hex = (c: string): string => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`
const unsafe = (text: string, lines: boolean): boolean => {
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i)
    if (c < 32 ? c !== 9 && (lines || c !== 10) : c === 0xfffe || c === 0xffff || (c >= 0xd800 && c <= 0xdfff)) return true
  }
  return false
}
function written(text: string, lines: boolean): string {
  const marked = text.includes('_x') ? text.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_') : text
  if (!unsafe(marked, lines)) return marked
  return Array.from(marked, (c) => { const n = c.charCodeAt(0); return c.length === 1 && (n < 32 ? n !== 9 && (lines || n !== 10) : n >= 0xfffe || (n >= 0xd800 && n <= 0xdfff)) ? hex(c) : c }).join('')
}
export const writeEscaped = (text: string): string => written(text, false)
export const writeEscapedName = (text: string): string => written(text, true).replaceAll('\n', '_x000a_')
