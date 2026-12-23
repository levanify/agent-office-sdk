import { largest } from '../model/extremes.ts'
import type { DelimitedOutput } from '@office/core'
import { bytesOfText, NotAnOfficeFile, strictUtf8, textOfBytes } from '@office/ooxml'

const euro: readonly number[] = [
  0x20ac, 0x81, 0x201a, 0x192, 0x201e, 0x2026, 0x2020, 0x2021, 0x2c6, 0x2030, 0x160, 0x2039, 0x152, 0x8d, 0x17d, 0x8f,
  0x90, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x2dc, 0x2122, 0x161, 0x203a, 0x153, 0x9d, 0x17e, 0x178,
]
const marks = { little: [0xff, 0xfe], big: [0xfe, 0xff] } as const
const joined = (bytes: Uint8Array, letter: (byte: number) => number): string => {
  const parts: string[] = []
  for (let i = 0; i < bytes.length; i += 8192)
    parts.push(
      String.fromCharCode(...bytes.subarray(i, i + 8192).map((b) => b)).replace(/[\u0080-\u009f]/g, (c) =>
        String.fromCharCode(letter(c.charCodeAt(0))),
      ),
    )
  return parts.join('')
}
function isUtf8(bytes: Uint8Array): boolean {
  let left = 0,
    least = 0x80,
    most = 0xbf
  for (const b of bytes) {
    if (left > 0) {
      if (b < least || b > most) return false
      left--
      least = 0x80
      most = 0xbf
      continue
    }
    if (b < 0x80) continue
    if (b < 0xc2 || b > 0xf4) return false
    left = b < 0xe0 ? 1 : b < 0xf0 ? 2 : 3
    least = b === 0xe0 ? 0xa0 : b === 0xf0 ? 0x90 : 0x80
    most = b === 0xed ? 0x9f : b === 0xf4 ? 0x8f : 0xbf
  }
  return left === 0
}
function wideWithoutMark(bytes: Uint8Array): readonly number[] | undefined {
  const seen = Math.min(bytes.length, 400)
  let even = 0,
    odd = 0
  for (let i = 0; i < seen; i++)
    if (bytes[i] === 0) {
      if (i % 2 === 0) even++
      else odd++
    }
  return seen < 2
    ? undefined
    : odd > seen / 4 && even === 0
      ? marks.little
      : even > seen / 4 && odd === 0
        ? marks.big
        : undefined
}
export function delimitedBytes(text: string, encoding: DelimitedOutput['encoding']): Uint8Array {
  if (encoding === 'utf-8') return bytesOfText(text)
  const bytes = new Uint8Array(text.length * 2)
  for (let i = 0; i < text.length; i++) {
    const unit = text.charCodeAt(i)
    bytes[2 * i] = unit & 255
    bytes[2 * i + 1] = unit >> 8
  }
  return bytes
}
export function csvText(bytes: Uint8Array, encoding?: DelimitedOutput['encoding']): string {
  if (encoding === 'utf-16le') {
    if (bytes[0] !== 0xff || bytes[1] !== 0xfe || bytes.length % 2 !== 0)
      throw new NotAnOfficeFile('Provide UTF-16LE text with a little-endian byte order mark and complete code units')
    const text = textOfBytes(bytes)
    if (!text.isWellFormed() || text.includes('\0'))
      throw new NotAnOfficeFile('The UTF-16LE worksheet contains invalid characters')
    return text
  }
  if (encoding === 'utf-8') {
    const marked = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf
    const text = strictUtf8(marked ? bytes.subarray(3) : bytes)
    if (text === undefined || text.includes('\0'))
      throw new NotAnOfficeFile('Provide valid UTF-8 text without null characters')
    return text
  }
  if ((bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff)) return textOfBytes(bytes)
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return textOfBytes(bytes.subarray(3))
  const wide = wideWithoutMark(bytes)
  if (wide !== undefined) return textOfBytes(Uint8Array.from([...wide, ...bytes]))
  return isUtf8(bytes) ? textOfBytes(bytes) : joined(bytes, (b) => euro[b - 0x80] ?? b)
}

export const mustQuote = (text: string): boolean => /[",;|\t\r\n]|^\s|\s$|^sep=/i.test(text)
export const writtenQuoted = (text: string): string => `"${text.replaceAll('"', '""')}"`
export interface CsvField {
  readonly text: string
  readonly quoted: boolean
}
const separators = [',', ';', '\t', '|'] as const
export function csvSeparator(
  text: string,
  preferred?: '\t' | ',',
): { readonly separator: string; readonly from: number } {
  const said = /^sep=(.)(?:\r\n|\r|\n|$)/i.exec(text)
  if (said !== null) return { separator: said[1] ?? ',', from: said[0].length }
  if (preferred !== undefined) return { separator: preferred, from: 0 }
  const scores = separators.map((separator) => {
    const rows = csvRows(text.slice(0, 64_000), 0, separator, 50),
      widths = rows.map((r) => r.length),
      most = largest(widths, 1)
    return {
      separator,
      score: most === 1 ? 0 : (widths.filter((w) => w === widths[0]).length / widths.length) * 100 + Math.min(most, 50),
    }
  })
  return { separator: scores.reduce((best, s) => (s.score > best.score ? s : best)).separator, from: 0 }
}
export function csvRows(text: string, from: number, separator: string, most: number): readonly (readonly CsvField[])[] {
  const rows: CsvField[][] = []
  let row: CsvField[] = [],
    at = from
  while (at < text.length && rows.length < most) {
    const { field, end } = fieldAt(text, at, separator),
      next = text[end]
    row.push(field)
    at = end + (next === '\r' && text[end + 1] === '\n' ? 2 : 1)
    if (next === separator) {
      if (at >= text.length) row.push({ text: '', quoted: false })
      else continue
    }
    rows.push(row)
    row = []
  }
  if (row.length > 0) rows.push(row)
  return rows
}
function fieldAt(text: string, from: number, separator: string): { readonly field: CsvField; readonly end: number } {
  if (text[from] !== '"') {
    const end = plainEnd(text, from, separator)
    return { field: { text: text.slice(from, end), quoted: false }, end }
  }
  const parts: string[] = []
  let at = from + 1
  for (;;) {
    const quote = text.indexOf('"', at)
    if (quote < 0) {
      const end = plainEnd(text, from, separator)
      return { field: { text: text.slice(from, end), quoted: false }, end }
    }
    parts.push(text.slice(at, quote))
    if (text[quote + 1] !== '"') {
      const end = plainEnd(text, quote + 1, separator)
      return { field: { text: parts.join('') + text.slice(quote + 1, end), quoted: true }, end }
    }
    parts.push('"')
    at = quote + 2
  }
}
function plainEnd(text: string, from: number, separator: string): number {
  let end = from
  while (end < text.length && text[end] !== separator && text[end] !== '\n' && text[end] !== '\r') end++
  return end
}
