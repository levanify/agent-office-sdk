import { BrokenXml } from './read.ts'

export const cutOff = (): never => { throw new BrokenXml('The file ends too early') }
function behind(text: string, mark: string, from: number): number {
  const at = text.indexOf(mark, from)
  return at < 0 ? cutOff() : at + mark.length
}
export function tagEnd(text: string, from: number): number {
  if (text.startsWith('<!--', from)) return behind(text, '-->', from)
  if (text.startsWith('<![CDATA[', from)) return behind(text, ']]>', from)
  if (text.startsWith('<?', from)) return behind(text, '?>', from)
  for (let i = from; i < text.length; i++) {
    const c = text.charCodeAt(i)
    if (c === 62) return i + 1
    if (c === 34 || c === 39) i = behind(text, text.charAt(i), i + 1) - 1
  }
  return cutOff()
}
export function elementEnd(text: string, start: number): number {
  let i = tagEnd(text, start), deep = text.charCodeAt(i - 2) === 47 ? 0 : 1
  while (deep > 0) {
    const tag = text.indexOf('<', i)
    if (tag < 0) return cutOff()
    const next = text.charCodeAt(tag + 1)
    i = tagEnd(text, tag)
    if (next === 47) deep--
    else if (next !== 33 && next !== 63 && text.charCodeAt(i - 2) !== 47) deep++
  }
  return i
}
const closing = '</sheetData>'
export function sheetDataEnd(text: string, start: number): number {
  const first = tagEnd(text, start)
  if (text.charCodeAt(first - 2) === 47) return first
  const end = text.indexOf(closing, first)
  return end >= 0 && end === text.lastIndexOf(closing) ? end + closing.length : elementEnd(text, start)
}
