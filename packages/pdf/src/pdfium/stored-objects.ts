import { Schema } from 'effect'
import type { Refusal } from '@office/core'
import { base64, fromBase64 } from '@office/draw'
import { PagePatch, stale } from '../model/page-arrangement.ts'
import { fieldsText, merged, storedFields } from './stored-fields.ts'

interface Stored {
  readonly bodies: ReadonlyMap<number, Uint8Array>
  readonly trailer: string
  readonly size: number
}

const head = '%PDF-1.7\r\n%\xa1\xb3\xc5\xd7\r\n'
const chunk = 3 * 8192
const largestLink = 16384

export function latin(bytes: Uint8Array): string {
  let text = ''
  for (let i = 0; i < bytes.length; i += chunk) text += String.fromCharCode(...bytes.subarray(i, i + chunk))
  return text
}

export const bytesOf = (text: string): Uint8Array => Uint8Array.from(text, (letter) => letter.charCodeAt(0))

function encoded(bytes: Uint8Array): string {
  let text = ''
  for (let i = 0; i < bytes.length; i += chunk) text += base64(bytes.subarray(i, i + chunk))
  return text
}

export function storedObjects(bytes: Uint8Array): Stored {
  const start = Number(/startxref\s+(\d+)\s+%%EOF\s*$/.exec(latin(bytes.subarray(-200)))?.[1])
  const table = latin(bytes.subarray(start))
  if (!table.startsWith('xref')) throw Error('PDFium saved a file without a plain table')
  const places: { readonly number: number; readonly at: number }[] = []
  const section = /\s*(\d+) (\d+)\s*\n/y
  const row = /(\d{10}) \d{5} ([nf])\s*/y
  let at = 4
  for (;;) {
    section.lastIndex = at
    const found = section.exec(table)
    if (found === null) break
    at = section.lastIndex
    for (let i = 0; i < Number(found[2]); i++) {
      row.lastIndex = at
      const entry = row.exec(table)
      if (entry === null) throw Error('PDFium saved a broken table')
      at = row.lastIndex
      if (entry[2] === 'n') places.push({ number: Number(found[1]) + i, at: Number(entry[1]) })
    }
  }
  const ordered = places.sort((a, b) => a.at - b.at)
  const trailer = table.slice(at, table.indexOf('startxref', at))
  return {
    bodies: new Map(ordered.map(({ number, at }, i) => [number, bytes.subarray(at, ordered[i + 1]?.at ?? start)])),
    trailer,
    size: Number(/\/Size (\d+)/.exec(trailer)?.[1]),
  }
}

const equal = (a: Uint8Array | undefined, b: Uint8Array | undefined): boolean =>
  a === b || (a !== undefined && b?.length === a.length && a.every((value, i) => value === b[i]))

export function difference(before: Uint8Array, after: Uint8Array): PagePatch {
  const old = storedObjects(before).bodies
  const next = storedObjects(after).bodies
  const text = (body: Uint8Array | undefined) => (body === undefined ? null : encoded(body))
  return Schema.decodeUnknownSync(PagePatch)({
    parts: [...new Set([...old.keys(), ...next.keys()])]
      .filter((number) => !equal(old.get(number), next.get(number)))
      .map((number) => ({ number, from: text(old.get(number)), to: text(next.get(number)) })),
  })
}

export function patched(bytes: Uint8Array, { parts }: PagePatch): Uint8Array | Refusal {
  const { bodies, trailer } = storedObjects(bytes)
  const next = new Map(bodies)
  for (const { number, from, to } of parts) {
    const body = next.get(number)
    const isSame = (body === undefined ? null : encoded(body)) === from
    if (isSame && to === null) next.delete(number)
    else if (isSame && to !== null) next.set(number, fromBase64(to))
    else {
      if (body === undefined || from === null || to === null) return stale()
      const joined = merged(latin(fromBase64(from)), latin(fromBase64(to)), latin(body))
      if (joined === undefined) return stale()
      next.set(number, bytesOf(joined))
    }
  }
  return written(next, trailer)
}

export function written(bodies: ReadonlyMap<number, Uint8Array>, trailer: string): Uint8Array {
  const numbers = [...bodies.keys()].sort((a, b) => a - b)
  const chunks = [bytesOf(head)]
  let length = head.length
  let table = 'xref\r\n0 1\r\n0000000000 65535 f\r\n'
  for (const number of numbers) {
    const body = bodies.get(number)
    if (body === undefined) continue
    table += `${number} 1\r\n${String(length).padStart(10, '0')} 00000 n\r\n`
    chunks.push(body)
    length += body.length
  }
  const size = (numbers.at(-1) ?? 0) + 1
  chunks.push(bytesOf(table + trailer.replace(/\/Size \d+/, `/Size ${size}`) + `startxref\r\n${length}\r\n%%EOF\r\n`))
  const result = new Uint8Array(chunks.reduce((sum, part) => sum + part.length, 0))
  let at = 0
  for (const part of chunks) {
    result.set(part, at)
    at += part.length
  }
  return result
}

interface Copy {
  readonly stored: Uint8Array
  readonly readable: Uint8Array
}

export function keepingEqual(before: Copy, after: Copy): Uint8Array {
  const { bodies, trailer } = storedObjects(after.stored)
  const [old, readableOld, readableNew] = [before.stored, before.readable, after.readable].map(
    (bytes) => storedObjects(bytes).bodies,
  )
  const next = new Map(bodies)
  for (const number of bodies.keys()) {
    const kept = old?.get(number)
    if (kept !== undefined && equal(readableOld?.get(number), readableNew?.get(number))) next.set(number, kept)
  }
  return written(next, trailer)
}

export function withOneTarget(bytes: Uint8Array): Uint8Array {
  const { bodies, trailer } = storedObjects(bytes)
  const next = new Map(bodies)
  for (const [number, body] of bodies) {
    if (body.length > largestLink) continue
    const stored = storedFields(latin(body))
    if (stored?.fields.get('/Subtype') !== '/Link' || !stored.fields.has('/A') || !stored.fields.has('/Dest')) continue
    const fields = new Map(stored.fields)
    fields.delete('/Dest')
    next.set(number, bytesOf(fieldsText({ ...stored, fields })))
  }
  return written(next, trailer)
}

export function inverseOf(patch: PagePatch): PagePatch {
  return Schema.decodeUnknownSync(PagePatch)({
    parts: patch.parts.map(({ number, from, to }) => ({ number, from: to, to: from })),
  })
}
