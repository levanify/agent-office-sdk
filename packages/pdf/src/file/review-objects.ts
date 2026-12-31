import { Result } from 'effect'
import { readAs, isRefusal, type Refusal } from '@office/core'
import { ReviewEntry, validAppend, type Reviews, type StoredReview } from '../model/annotation-review.ts'
import { pageId } from '../model/outline.ts'
import { invalid, latin, openObjects, reference, unsupported, type ObjectFile, type Value } from './objects.ts'
import { writeAnnotations } from './annotation-page.ts'
import type { Sheet } from './page-tree.ts'
import { readDrawings } from './drawing-objects.ts'
import { readMarkup } from './markup-objects.ts'

function hex(text: string) {
  let result = '<FEFF'
  for (let i = 0; i < text.length; i++) result += text.charCodeAt(i).toString(16).toUpperCase().padStart(4, '0')
  return result + '>'
}
function decode(value: Value | undefined) {
  if (typeof value !== 'string' || !/^<FEFF(?:[0-9A-F]{4})*>$/.test(value)) return undefined
  let result = ''
  for (let i = 5; i < value.length - 1; i += 4)
    result += String.fromCharCode(Number.parseInt(value.slice(i, i + 4), 16))
  return result
}
const labels = Object.freeze({ open: 'None', accepted: 'Accepted', rejected: 'Rejected', resolved: 'Completed' })
const form = '<< /Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >> /Length 3 >>\nstream\nq Q\nendstream'
function objects(entry: ReviewEntry, parent: string, appearance: string) {
  const { id, annotation, position, author, at, before, state, reply } = entry
  const changed = before !== state ? ' /StateModel (Review) /State (' + labels[state] + ')' : ''
  const when = 'D:' + at.slice(0, 19).replace(/[-T:]/g, '') + (at.endsWith('Z') ? 'Z' : '')
  const data = [annotation, position, at, before, state].join(' ')
  const description =
    '<< /Type /Annot /Subtype /Text /Rect [0 0 1 1] /F 2 /IRT ' +
    parent +
    ' /RT /R /NM (' +
    id +
    ') /T ' +
    hex(author) +
    ' /M (' +
    when +
    ') /Contents ' +
    hex(reply ?? '') +
    changed +
    ' /AOReview (' +
    data +
    ') /AP << /N ' +
    appearance +
    ' >> >>'
  return { annotation: description, form }
}
function parse(value: Value) {
  if (typeof value !== 'string' || !value.startsWith('(') || !value.endsWith(')')) return undefined
  return value.slice(1, -1)
}
function same(file: ObjectFile, ref: string, body: string) {
  const raw = file.raw(ref)
  return raw !== undefined && latin(raw) === ref.slice(0, -1) + 'obj\n' + body + '\nendobj'
}
export function readAnnotations(pages: readonly Sheet[], file: ObjectFile) {
  const saved = readDrawings(pages, file)
  if (isRefusal(saved)) return saved
  const figures = saved.entries
  const marked = readMarkup(saved.remaining, file)
  if (isRefusal(marked)) return marked
  const marks = marked.entries
  const entries = new Map<string, StoredReview>()
  const links: Sheet[] = []
  const refs = new Set<string>()
  for (const page of marked.links) {
    const list = page.annotations
    if (list === undefined) {
      links.push(page)
      continue
    }
    if (typeof list !== 'object' || list.kind !== 'array') return unsupported()
    const items: Value[] = []
    for (const item of list.items) {
      const ref = reference(item)
      if (ref === undefined || refs.has(ref)) return unsupported()
      const object = file.resolve(ref)
      if (isRefusal(object)) return object
      const fields = object.fields
      const tag = fields.get('/AOReview')
      if (tag === undefined) {
        items.push(item)
        continue
      }
      const [annotation, position, at, before, state] = parse(tag)?.split(' ') ?? []
      const reply = decode(fields.get('/Contents'))
      const entry = readAs(ReviewEntry, {
        id: parse(fields.get('/NM') ?? ''),
        annotation,
        position: Number(position),
        at,
        before,
        state,
        target: pageId(page.id),
        author: decode(fields.get('/T')),
        ...(reply === '' ? {} : { reply }),
      })
      const ap = fields.get('/AP')
      const appearance = typeof ap === 'object' && ap.kind === 'dictionary' ? reference(ap.fields.get('/N')) : undefined
      if (
        Result.isFailure(entry) ||
        reply === undefined ||
        appearance === undefined ||
        refs.has(appearance) ||
        isRefusal(file.resolve(appearance)) ||
        !validAppend({ entries, marks, figures }, entry.success)
      )
        return invalid()
      const parent = (marks.get(entry.success.annotation) ?? figures.get(entry.success.annotation))?.annotation
      if (parent === undefined) return invalid()
      const expected = objects(entry.success, parent, appearance)
      if (!same(file, ref, expected.annotation) || !same(file, appearance, form)) return invalid()
      refs.add(ref)
      refs.add(appearance)
      entries.set(entry.success.id, { entry: entry.success, annotation: ref, appearance })
    }
    links.push({ ...page, annotations: { kind: 'array', items } })
  }
  return { links, figures, marks, reviews: entries }
}
export function writeReviews(bytes: Uint8Array | Refusal, pages: readonly Sheet[], before: Reviews, after: Reviews) {
  if (isRefusal(bytes) || before === after) return bytes
  const file = openObjects(bytes)
  if (isRefusal(file)) return file
  const parents = new Map<string, string>()
  for (const page of pages) {
    const body = file.resolve(page.id)
    if (isRefusal(body)) return body
    const list = body.fields.get('/Annots')
    if (typeof list !== 'object' || list.kind !== 'array') continue
    for (const item of list.items) {
      const ref = reference(item)
      if (ref === undefined) return unsupported()
      const object = file.resolve(ref)
      if (isRefusal(object)) return object
      if (!object.fields.has('/AOMark') && !object.fields.has('/AODrawing')) continue
      const name = parse(object.fields.get('/NM') ?? '')
      if (name === undefined || parents.has(name)) return invalid()
      parents.set(name, ref)
    }
  }
  for (const { entry } of after.values()) if (!parents.has(entry.annotation)) return unsupported()
  return writeAnnotations(
    bytes,
    pages,
    before,
    after,
    (item) => item.entry.target,
    ({ entry }, appearance) => {
      const parent = parents.get(entry.annotation)
      if (parent === undefined) throw Error('Missing PDF review anchor')
      return objects(entry, parent, appearance)
    },
  )
}
