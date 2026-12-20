import { isRefusal, refuse, type Refusal } from '@office/core'
import { commands } from './content.ts'
import { pageImages } from './images.ts'
import { dictionary, invalid, unsupported, type Dictionary, type Resolve, type Value } from './objects.ts'
import type { Sheet } from './page-tree.ts'

export interface Glyph { readonly left: number; readonly right: number; readonly top: number; readonly bottom: number }
interface Line { readonly text: string; readonly glyphs: readonly Glyph[] }
interface Metrics { readonly font: Dictionary; readonly descriptor: Dictionary; readonly widths: readonly Value[]; readonly first: number; readonly ascent: number; readonly descent: number }

export function metrics(sheet: Sheet, resolve: Resolve, name: string): Metrics | Refusal {
  const resources = dictionary(sheet.resources, resolve)
  if (isRefusal(resources)) return resources
  const fonts = dictionary(resources.get('/Font'), resolve)
  if (isRefusal(fonts)) return fonts
  const font = dictionary(fonts.get(name), resolve)
  if (isRefusal(font)) return font
  if (font.get('/Subtype') !== '/Type1' || font.get('/Encoding') !== '/WinAnsiEncoding' || font.has('/ToUnicode')) return refuse('unsupported', 'Search requires a simple WinAnsi Type 1 font')
  const widths = font.get('/Widths'), first = font.get('/FirstChar'), last = font.get('/LastChar')
  if (typeof widths !== 'object' || widths.kind !== 'array' || typeof first !== 'number' || typeof last !== 'number' || !Number.isInteger(first) || first < 0 || last > 255 || last - first + 1 !== widths.items.length) return unsupported()
  const descriptor = dictionary(font.get('/FontDescriptor'), resolve)
  if (isRefusal(descriptor)) return descriptor
  const ascent = descriptor.get('/Ascent'), descent = descriptor.get('/Descent')
  if (typeof ascent !== 'number' || typeof descent !== 'number' || ascent <= 0 || ascent > 10000 || descent > 0 || descent < -10000) return unsupported()
  return { font, descriptor, widths: widths.items, first, ascent, descent }
}

export function letters(sheet: Sheet, resolve: Resolve, body: string, budget: number): readonly Line[] | Refusal {
  if (!/\bBT\b/.test(body)) {
    const drawing = commands(sheet, resolve, pageImages(sheet.resources, resolve).image)
    return isRefusal(drawing) ? drawing : []
  }
  const lines: Line[] = [], numbers: number[] = []
  let glyphs: Glyph[] = [], text = '', x = 0, y = 0, start = 0, size = 0, active = false
  let font: Metrics | undefined, name: string | undefined, literal: string | undefined
  const flush = (): void => {
    if (text.length > 0) lines.push({ text, glyphs })
    text = ''
    glyphs = []
  }
  const token = /[\t\n\f\r ]+|%[^\n\r]*|\((?:[^()\\]|\\[()\\])*\)|\/[\w.-]+|[+-]?(?:\d+\.?\d*|\.\d+)|[a-zA-Z]+/y
  while (token.lastIndex < body.length) {
    const part = token.exec(body)?.[0]
    if (part === undefined) return unsupported()
    if (/^[\s%]/.test(part)) continue
    if (!active) {
      if (part !== 'BT') return unsupported()
      active = true
      start = x = y = 0
    } else if (literal !== undefined) {
      if (part !== 'Tj' || font === undefined || literal.length > budget) return unsupported()
      budget -= literal.length
      for (const char of literal) {
        const width = font.widths[char.charCodeAt(0) - font.first]
        if (typeof width !== 'number' || width <= 0 || width > 10000) return unsupported()
        const right = x + width * size / 1000
        glyphs.push({ left: x, right, top: y + font.ascent * size / 1000, bottom: y + font.descent * size / 1000 })
        x = right
      }
      text += literal
      literal = undefined
    } else if (/^[+.\d-]/.test(part)) {
      const n = Number(part)
      if (numbers.length >= 6 || Math.abs(n) > 1000000) return invalid()
      numbers.push(n)
    } else if (name !== undefined) {
      if (part !== 'Tf' || numbers.length !== 1) return unsupported()
      const face = metrics(sheet, resolve, name)
      if (isRefusal(face)) return face
      font = face
      size = numbers[0] ?? 0
      if (size <= 0) return unsupported()
      numbers.length = 0
      name = undefined
    } else if (part === 'Td' && numbers.length === 2) {
      flush()
      start += numbers[0] ?? 0
      y += numbers[1] ?? 0
      x = start
      numbers.length = 0
    } else if (part === 'rg' && numbers.length === 3 && numbers.every((n) => n >= 0 && n <= 1)) numbers.length = 0
    else if (numbers.length !== 0) return unsupported()
    else if (part === 'ET') {
      flush()
      active = false
    } else if (part.startsWith('/')) name = part
    else if (part.startsWith('(') && /^[ -~]+$/.test(part)) literal = part.slice(1, -1).replaceAll(/\\([()\\])/g, '$1')
    else return refuse('unsupported', 'Search requires plain horizontal text with explicit widths')
  }
  return active ? invalid() : lines
}
