import { isRefusal, refuse, type Refusal } from '@office/core'
import { Mark, markHeight, type Marked, type Marks, type MarkUpdate, type VisibleGlyph } from '../model/markup.ts'
import { quad } from '../model/glyph.ts'
import { pageId } from '../model/outline.ts'
import { transform } from '../model/page-space.ts'
import { contents } from './content.ts'
import { letters } from './letters.ts'
import {
  invalid,
  latin,
  openObjects,
  reference,
  unsupported,
  type ObjectBody,
  type ObjectFile,
  type Value,
} from './objects.ts'
import { pdfReference } from './page-links.ts'
import type { Sheet } from './page-tree.ts'
import { annotationBody, annotationPage } from './annotation-page.ts'
import { writeObjects } from './save-pdf.ts'

export function glyphReader(pages: readonly Sheet[], file: ObjectFile) {
  const targets = new Map(pages.map((sheet) => [pageId(sheet.id), sheet]))
  return (target: Mark['target']): readonly (VisibleGlyph | undefined)[] | Refusal => {
    const page = targets.get(target)
    if (page === undefined) return refuse('unsupported', 'Search the saved page before marking it')
    const stream = contents(page, file.resolve)
    if (isRefusal(stream)) return stream
    const lines = letters(page, file.resolve, latin(stream), 100000)
    if (isRefusal(lines)) return lines
    const matrix = transform(page, 1, 0, 0)
    return lines.flatMap((line) =>
      line.glyphs.map((g) =>
        g.left >= page.left && g.right <= page.right && g.bottom >= page.bottom && g.top <= page.top
          ? { ...g, quad: quad(matrix, g) }
          : undefined,
      ),
    )
  }
}
const number = (value: number) => String(Number(value.toFixed(6)))
const numbers = (values: readonly number[]) => values.map(number).join(' ')
function objects({ mark, glyphs }: Marked, appearance: string, unit: number) {
  const { id, kind, color, thickness, start, count } = mark
  const highlight = kind === 'highlight'
  const type = highlight ? 'Highlight' : kind === 'underline' ? 'Underline' : 'StrikeOut'
  const rgb = numbers([1, 3, 5].map((offset) => Number.parseInt(color.slice(offset, offset + 2), 16) / 255))
  const box = numbers([
    Math.min(...glyphs.map((g) => g.left)),
    Math.min(...glyphs.map((g) => g.bottom)),
    Math.max(...glyphs.map((g) => g.right)),
    Math.max(...glyphs.map((g) => g.top)),
  ])
  const points = numbers(
    glyphs.flatMap(({ left, top, right, bottom }) => [left, top, right, top, left, bottom, right, bottom]),
  )
  const settings = [id, color, start, count, thickness ?? 0].join(' ')
  const annotation =
    '<< /Type /Annot /Subtype /' +
    type +
    ' /NM (' +
    id +
    ') /F 4 /Rect [' +
    box +
    '] /QuadPoints [' +
    points +
    '] /C [' +
    rgb +
    '] /AOMark (' +
    settings +
    ') /AP << /N ' +
    appearance +
    ' >> >>'
  const paths = glyphs.map((g) => {
    if (highlight) return numbers([g.left, g.bottom, g.right - g.left, g.top - g.bottom]) + ' re'
    const y = markHeight(mark, g)
    return numbers([g.left, y]) + ' m ' + numbers([g.right, y]) + ' l'
  })
  const body =
    'q ' +
    (highlight ? '/A gs ' + rgb + ' rg' : rgb + ' RG ' + number((thickness ?? 1) / unit) + ' w') +
    '\n' +
    paths.join('\n') +
    (highlight ? ' f' : ' S') +
    ' Q'
  const resources = highlight ? '<< /ExtGState << /A << /Type /ExtGState /ca 0.35 >> >> >>' : '<< >>'
  const form =
    '<< /Type /XObject /Subtype /Form /BBox [' +
    box +
    '] /Resources ' +
    resources +
    ' /Length ' +
    body.length +
    ' >>\nstream\n' +
    body +
    '\nendstream'
  return { annotation, form }
}
export function marked(mark: Mark, letters: readonly (VisibleGlyph | undefined)[]) {
  const glyphs = letters.slice(mark.start, mark.start + mark.count).filter((g) => g !== undefined)
  return glyphs.length === mark.count ? { mark, glyphs } : undefined
}
function matches(file: ObjectFile, ref: string, body: string) {
  const raw = file.raw(ref)
  return raw !== undefined && latin(raw) === ref.slice(0, -1) + 'obj\n' + body + '\nendobj'
}
export function readMarkup(pages: readonly Sheet[], file: ObjectFile) {
  const entries = new Map<string, Marked>(),
    refs = new Set<string>(),
    links: Sheet[] = []
  const read = glyphReader(pages, file)
  let count = 0,
    remaining = 16384,
    budget = 100000
  for (const page of pages) {
    const list = page.annotations
    if (list === undefined) {
      links.push(page)
      continue
    }
    if (typeof list !== 'object' || list.kind !== 'array' || (count += list.items.length) > 4096) return unsupported()
    const items: Value[] = []
    let line: readonly (VisibleGlyph | undefined)[] | undefined
    for (const entry of list.items) {
      const ref = reference(entry)
      if (ref === undefined || refs.has(ref)) return unsupported()
      const object = file.resolve(ref)
      if (isRefusal(object)) return object
      const { fields } = object
      const tag = fields.get('/AOMark')
      if (tag === undefined) {
        items.push(entry)
        continue
      }
      const ap = fields.get('/AP')
      const appearance = typeof ap === 'object' && ap.kind === 'dictionary' ? reference(ap.fields.get('/N')) : undefined
      if (
        typeof tag !== 'string' ||
        appearance === undefined ||
        refs.has(appearance) ||
        isRefusal(file.resolve(appearance))
      )
        return invalid()
      const [id, color, start, length, width] = tag.slice(1, -1).split(' ')
      const subtype = fields.get('/Subtype')
      const kind = subtype === '/Highlight' ? 'highlight' : subtype === '/Underline' ? 'underline' : 'strike'
      const target = pageId(page.id)
      const parsed = Mark.safeParse({
        id,
        target,
        kind,
        color,
        start: Number(start),
        count: Number(length),
        ...(kind === 'highlight' ? {} : { thickness: Number(width) }),
      })
      if (!parsed.success || entries.has(parsed.data.id)) return invalid()
      if (entries.size >= 512 || (remaining -= parsed.data.count) < 0) return unsupported()
      if (line === undefined) {
        const result = read(target)
        if (isRefusal(result)) return result
        budget -= result.length
        if (budget < 0) return unsupported()
        line = result
      }
      const item = marked(parsed.data, line)
      if (item === undefined) return invalid()
      const expected = objects(item, appearance, page.unit)
      if (!matches(file, ref, expected.annotation) || !matches(file, appearance, expected.form)) return invalid()
      entries.set(parsed.data.id, { ...item, annotation: ref, appearance })
      refs.add(ref)
      refs.add(appearance)
    }
    links.push({ ...page, annotations: { kind: 'array', items } })
  }
  return { entries, links }
}
export function changedMarks(initial: Marks, update: MarkUpdate, read: ReturnType<typeof glyphReader>) {
  const next = new Map(initial)
  const { mark, before, after } = update
  if (before === after) return initial
  if (!after) next.delete(mark.id)
  else {
    const glyphs = read(mark.target)
    if (isRefusal(glyphs)) return undefined
    const item = marked(mark, glyphs)
    if (item === undefined) return undefined
    next.set(mark.id, item)
  }
  return next
}
export function writeMarkup(bytes: Uint8Array | Refusal, pages: readonly Sheet[], before: Marks, after: Marks) {
  if (isRefusal(bytes) || before === after) return bytes
  const file = openObjects(bytes)
  if (isRefusal(file)) return file
  const bodies: ObjectBody[] = []
  for (let i = 1; i <= file.count; i++) {
    const ref = i + ' 0 R'
    const generation = file.free.get(i)
    if (generation !== undefined) {
      bodies.push({ generation })
      continue
    }
    if (isRefusal(file.resolve(ref))) return unsupported()
    const body = file.raw(ref)
    if (body === undefined) return unsupported()
    bodies.push(body)
  }
  const changed = new Set<Mark['target']>()
  const remove = new Set<string>()
  const add = new Map<Mark['target'], string[]>()
  for (const [id, item] of before) {
    if (after.has(id)) continue
    if (item.annotation === undefined || item.appearance === undefined) return unsupported()
    for (const ref of [item.annotation, item.appearance]) {
      remove.add(ref)
      bodies[Number.parseInt(ref, 10) - 1] = { generation: 1 }
    }
    changed.add(item.mark.target)
  }
  const units = new Map(pages.map((page) => [pageId(page.id), page.unit]))
  for (const [id, item] of after) {
    if (before.has(id)) continue
    const target = item.mark.target,
      unit = units.get(target)
    if (unit === undefined) return unsupported()
    const ref = String(bodies.length + 1) + ' 0 R',
      appearance = String(bodies.length + 2) + ' 0 R'
    const result = objects(item, appearance, unit)
    bodies.push(annotationBody(ref, result.annotation), annotationBody(appearance, result.form))
    changed.add(target)
    add.set(target, [...(add.get(target) ?? []), ref])
  }
  for (const target of changed) {
    const ref = pdfReference(target)
    const page = annotationPage(file, ref, remove, add.get(target) ?? [])
    if (page === undefined) return unsupported()
    bodies[Number.parseInt(ref, 10) - 1] = page
  }
  return writeObjects(file, bodies)
}
