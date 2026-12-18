import { smallest } from '../model/extremes.ts'
import { BrokenXml, cutOff, elementEnd, namespaceOf, readXml, sheetDataEnd, tagEnd, writeXml, type Element } from '@office/ooxml'

export interface Slice { readonly name: string; readonly text: string }
export interface Sliced { readonly open: string; readonly children: readonly Slice[]; readonly close: string }

const unpaired = (name: string): never => { throw new BrokenXml(`<${name}> is not closed where it should be`) }
function isPaired(text: string, name: string): boolean {
  if (text.includes('<![CDATA[')) return true
  let open = 0
  for (const [tag] of text.matchAll(new RegExp(`<(?:/${name}\\s*|${name}(?:\\s[^>]*)?)>`, 'g'))) {
    if (tag.charCodeAt(1) === 47) open--
    else if (tag.charCodeAt(tag.length - 2) !== 47) open++
    if (open < 0 || open > 1) return false
  }
  return open === 0
}
function readsWhole(text: string): boolean { try { readXml(text); return true } catch (problem) { if (problem instanceof BrokenXml) return false; throw problem } }
function nameAt(text: string, tag: number): string {
  let i = tag + 1
  for (let c = text.charCodeAt(i); c > 32 && c !== 47 && c !== 62; c = text.charCodeAt(i)) i++
  return text.slice(tag + 1, i)
}
export function slicesOf(text: string): Sliced {
  let start = text.indexOf('<')
  while (text.charCodeAt(start + 1) === 63 || text.charCodeAt(start + 1) === 33) start = text.indexOf('<', tagEnd(text, start))
  if (start < 0) return cutOff()
  const name = nameAt(text, start), open = tagEnd(text, start), close = `</${name}>`
  if (text.charCodeAt(open - 2) === 47) return { open: `${text.slice(0, open - 2).trimEnd()}>`, children: [], close }
  const children: Slice[] = [], end = text.lastIndexOf('</')
  if (end < open || !text.startsWith(`</${name}`, end) || !text.slice(end + name.length + 2).trimStart().startsWith('>')) return cutOff()
  for (let at = open; at < end;) {
    const tag = text.indexOf('<', at)
    if (tag > at) children.push({ name: '', text: text.slice(at, Math.min(tag, end)) })
    if (tag >= end) break
    const child = nameAt(text, tag)
    if (child.startsWith('/')) return unpaired(child.slice(1))
    const to = child === 'sheetData' ? sheetDataEnd(text, tag) : elementEnd(text, tag), inside = text.slice(tag, to)
    if (to > end) return cutOff()
    if (child === 'sheetData') { const apart = ['c', 'row'].find((part) => !isPaired(inside, part)); if (apart !== undefined && !readsWhole(inside)) return unpaired(apart) }
    children.push({ name: child, text: inside })
    at = to
  }
  return { open: text.slice(0, open), children, close: text.slice(end) }
}

export const treeOf = (slice: Slice): Element => readXml(slice.text)
export const sliceOf = (e: Element): Slice => ({ name: e.name, text: writeXml(e, false) })
export const slicesNamed = (sliced: Sliced, ...names: readonly string[]): readonly Slice[] => sliced.children.filter((c) => names.includes(c.name))
export const treesNamed = (sliced: Sliced, ...names: readonly string[]): readonly Element[] => slicesNamed(sliced, ...names).map(treeOf)
export function namesUsed(text: string): ReadonlySet<string> {
  const found = new Set<string>()
  for (const m of text.matchAll(/[<\s]([A-Za-z][\w.]*):[A-Za-z]/g)) if (m[1] !== undefined) found.add(m[1])
  return found
}
export function declaring(open: string, inside: string): string {
  const missing = [...namesUsed(inside)].filter((p) => p !== 'xmlns' && p !== 'xml' && !open.includes(`xmlns:${p}=`) && namespaceOf(p) !== undefined && !inside.includes(`xmlns:${p}=`))
  return missing.length === 0 ? open : `${open.slice(0, -1)}${missing.map((p) => ` xmlns:${p}="${namespaceOf(p) ?? ''}"`).join('')}>`
}
export function replaced(sliced: Sliced, names: readonly string[], next: readonly Slice[], order: readonly string[]): Sliced {
  const first = sliced.children.findIndex((c) => names.includes(c.name)), others = sliced.children.filter((c) => !names.includes(c.name))
  const rank = smallest(names.map((n) => order.indexOf(n)).filter((n) => n >= 0), Infinity)
  const later = others.findIndex((c) => c.name !== '' && order.indexOf(c.name) > rank)
  const spot = first >= 0 ? sliced.children.slice(0, first).filter((c) => !names.includes(c.name)).length : later < 0 ? others.length : later
  return { ...sliced, open: declaring(sliced.open, next.map((n) => n.text).join('')), children: [...others.slice(0, spot), ...next, ...others.slice(spot)] }
}
export const joined = (sliced: Sliced): string => sliced.open + sliced.children.map((c) => c.text).join('') + sliced.close
