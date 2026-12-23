import { elementsOf, everyElement, textOf, type Element } from '@office/ooxml'
import { linesIn, type ContentsField } from './contents-lines.ts'
import type { DocReader } from './doc.ts'
import { fieldSeats, saidBy, type FieldSeat } from './field-results.ts'
import { fieldsIn } from './fields.ts'
import { fieldName } from './inline.ts'
import { fieldLocked } from './page-fields.ts'
import { referenceNumbers, type Numbers } from './reference-numbers.ts'
import { idOf, isOn } from './tree.ts'
import {
  clockAnswer,
  clockPicture,
  conditionAnswer,
  plainPage,
  plainPageReference,
  plainReference,
} from './word-expressions.ts'

type State = 'current' | 'stale' | 'unsupported' | 'locked' | 'time-dependent' | 'layout' | 'contents'
export interface WordField {
  readonly code: string
  readonly cached: string
  readonly state: State
}
interface Result {
  readonly name: string
  readonly info: WordField
  readonly values: ReadonlyMap<Element, string>
  readonly page: Element | undefined
  readonly contents: ContentsField | undefined
}
const short = (s: string) => (s.length > 1024 ? s.slice(0, 1023) + '…' : s)
const details = (code: string, cached: string, state: State): WordField => ({
  code: short(code),
  cached: short(cached),
  state,
})
const untouched = (code: string, cached: string, state: State): Result => ({
  name: fieldName(code),
  info: details(code, cached, state),
  values: new Map(),
  page: undefined,
  contents: undefined,
})
interface Part {
  readonly seat: FieldSeat
  readonly nth: number
  readonly pieces: readonly (Part | string)[]
  readonly unsafe: boolean
}
function groups(p: Element): readonly Part[] {
  const seats = fieldSeats(p)
  const parts = new Map(seats.map((seat, nth) => [seat.start, { seat, nth }]))
  const roots: Part[] = [],
    stack: Element[] = []
  const pieces = new Map<Element, (Part | string)[]>(),
    separated = new Set<Element>(),
    unsafe = new Set<Element>()
  for (const node of everyElement(p)) {
    const top = stack.at(-1),
      kind = node.name === 'w:fldChar' ? node.attributes['w:fldCharType'] : undefined
    const start = parts.get(node)
    if (start !== undefined) {
      if (kind === 'begin') {
        stack.push(node)
        pieces.set(node, [])
        if (top !== undefined && separated.has(top)) unsafe.add(top)
      } else if (top === undefined) roots.push({ ...start, pieces: [start.seat.code], unsafe: false })
      else unsafe.add(top)
      continue
    }
    if (top === undefined) continue
    const active = parts.get(top)
    if (active !== undefined && node === active.seat.end) {
      stack.pop()
      const outer = stack.at(-1),
        field = { ...active, pieces: pieces.get(top) ?? [], unsafe: unsafe.has(top) }
      if (outer === undefined) roots.push(field)
      else pieces.get(outer)?.push(field)
    } else if (kind === 'separate') separated.add(top)
    else if (kind === 'begin' || kind === 'end') unsafe.add(top)
    else if (node.name === 'w:instrText' && !separated.has(top)) pieces.get(top)?.push(textOf(node))
  }
  return roots
}
const plain = (f: FieldSeat) =>
  f.results.every(
    (r) => r.name === 'w:t' || (r.name === 'w:r' && elementsOf(r).every((t) => t.name === 'w:rPr' || t.name === 'w:t')),
  )
function evaluate(group: Part, id: string, numbers: () => Numbers, now: string | undefined, depth = 0): Result {
  const { seat, nth, pieces } = group
  const { code, start } = seat,
    name = fieldName(code),
    cached = saidBy(seat)
  const skip = untouched(code, cached, fieldLocked(seat) ? 'locked' : 'unsupported')
  if (fieldLocked(seat) || group.unsafe || depth > 6 || !plain(seat) || code.length > 4096) return skip
  const values = new Map<Element, string>()
  let answer: string | undefined
  if (name === 'IF') {
    let resolved = ''
    for (const part of pieces) {
      if (typeof part === 'string') resolved += part
      else {
        const operand = evaluate(part, id, numbers, now, depth + 1)
        const value = operand.values.get(part.seat.start)
        if (value === undefined || /["\\]/.test(value) || !['REF', 'NOTEREF', 'SEQ', 'IF'].includes(operand.name))
          return skip
        resolved += '"' + value + '"'
        for (const [node, text] of operand.values) values.set(node, text)
      }
      if (resolved.length > 4096) return skip
    }
    answer = conditionAnswer(resolved.trim())
  } else if (pieces.some((part) => typeof part !== 'string')) return skip
  else if (name === 'DATE' || name === 'TIME') {
    if (now === undefined) return clockPicture(code) === undefined ? skip : untouched(code, cached, 'time-dependent')
    answer = clockAnswer(code, now)
  } else if (['REF', 'NOTEREF', 'SEQ'].includes(name) && plainReference(code)) answer = numbers().get(id + ' ' + nth)
  else if (plainPage(code) || plainPageReference(code)) return { ...untouched(code, cached, 'layout'), page: start }
  if (answer === undefined) return skip
  values.set(start, answer)
  const state = name === 'DATE' || name === 'TIME' ? 'time-dependent' : answer === cached ? 'current' : 'stale'
  return { ...untouched(code, cached, state), values }
}
function contentsResult(doc: DocReader, field: ContentsField): Result {
  const { code, paragraphs } = field,
    lines = linesIn(doc, paragraphs)
  const cached = paragraphs.map((p) => doc.inline(p).text).join('\n')
  const locked = paragraphs.some((p) =>
    [...everyElement(p)].some(
      (e) => (e.name === 'w:fldChar' || e.name === 'w:fldSimple') && isOn(e.attributes['w:fldLock'] ?? '0'),
    ),
  )
  if (locked) return untouched(code, cached, 'locked')
  if (
    lines === undefined ||
    !/^TOC(?:\s+\\(?:[hzu]|o\s+"[1-9]-[1-9]"))*$/i.test(code) ||
    lines.lines.some((p) => fieldSeats(p).some((f) => !plainPageReference(f.code)))
  )
    return untouched(code, cached, 'unsupported')
  return { ...untouched(code, cached, 'contents'), contents: field }
}
export function fieldsFor(doc: DocReader, now?: string) {
  let calculated: Numbers | undefined
  const numbers = () => (calculated ??= referenceNumbers(doc))
  const across = new Map<string, Result[]>()
  const remember = (key: string | undefined, row?: Result) => {
    if (key === undefined) return
    const rows = across.get(key) ?? []
    if (row !== undefined) rows.push(row)
    across.set(key, rows)
  }
  for (const field of doc.contentsFields) {
    const [first, ...rest] = field.paragraphs
    if (first !== undefined) remember(idOf(first), contentsResult(doc, field))
    for (const p of rest) remember(idOf(p))
  }
  for (const field of fieldsIn(doc.paragraphs)) {
    if (field.ended && (field.paragraphs.length === 1 || field.name === 'TOC')) continue
    for (const id of field.paragraphs) remember(id, untouched(field.code, '', 'unsupported'))
  }
  return (p: Element): readonly Result[] => {
    const id = idOf(p)
    if (id === undefined) return []
    return across.get(id) ?? (doc.holds(p).fields ? groups(p).map((part) => evaluate(part, id, numbers, now)) : [])
  }
}
