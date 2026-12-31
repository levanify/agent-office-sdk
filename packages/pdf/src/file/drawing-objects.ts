import { Result } from 'effect'
import { readAs, isRefusal, type Refusal } from '@office/core'
import { pageId } from '../model/outline.ts'
import { bounded, Figure, fits, type Figures, type DrawingEntry } from '../model/page-drawing.ts'
import { geometry } from '../model/drawing-geometry.ts'
import { invalid, latin, reference, unsupported, type ObjectFile, type Value } from './objects.ts'
import { writeAnnotations } from './annotation-page.ts'
import type { Sheet } from './page-tree.ts'
const number = (n: number) => String(Number(n.toFixed(6)))
const point = ({ x, y }: { readonly x: number; readonly y: number }) => number(x) + ' ' + number(y)
function objects({ figure }: DrawingEntry, appearance: string) {
  const { color, paths, lines, bounds } = geometry(figure)
  const rgb = [1, 3, 5].map((i) => number(Number.parseInt(color.slice(i, i + 2), 16) / 255)).join(' ')
  const box = [bounds.left, bounds.bottom, bounds.right, bounds.top].map(number).join(' ')
  const description =
    figure.kind === 'ink'
      ? '/Subtype /Ink /InkList [' + paths.map((row) => '[' + row.map(point).join(' ') + ']').join(' ') + ']'
      : '/Subtype /Stamp /Name /' + figure.template + ' /Contents (' + figure.template + ' ' + figure.date + ')'
  const data = JSON.stringify(figure)
    .match(/.{1,160}/g)
    ?.map((chunk) => '(' + chunk + ')')
    .join(' ')
  const annotation =
    '<< /Type /Annot ' +
    description +
    ' /NM (' +
    figure.id +
    ') /F 4 /C [' +
    rgb +
    '] /Rect [' +
    box +
    '] /AP << /N ' +
    appearance +
    ' >> /AODrawing [' +
    data +
    '] >>'
  const body =
    'q ' +
    rgb +
    ' RG\n' +
    lines.map(({ from, to, width }) => number(width) + ' w ' + point(from) + ' m ' + point(to) + ' l S').join('\n') +
    '\nQ'
  const form =
    '<< /Type /XObject /Subtype /Form /BBox [' +
    box +
    '] /Resources << >> /Length ' +
    body.length +
    ' >>\nstream\n' +
    body +
    '\nendstream'
  return { annotation, form }
}
function metadata(value: Value) {
  if (typeof value !== 'object' || value.kind !== 'array' || value.items.length > 2048) return undefined
  const chunks: string[] = []
  for (const item of value.items) {
    if (typeof item !== 'string' || !item.startsWith('(') || !item.endsWith(')')) return undefined
    chunks.push(item.slice(1, -1))
  }
  try {
    return Result.getOrUndefined(readAs(Figure, JSON.parse(chunks.join(''))))
  } catch (error) {
    if (error instanceof SyntaxError) return undefined
    throw error
  }
}
export function readDrawings(pages: readonly Sheet[], file: ObjectFile) {
  const entries = new Map<string, DrawingEntry>(),
    refs = new Set<string>(),
    remaining: Sheet[] = []
  let count = 0
  for (const page of pages) {
    const list = page.annotations
    if (list === undefined) {
      remaining.push(page)
      continue
    }
    if (typeof list !== 'object' || list.kind !== 'array' || (count += list.items.length) > 4096) return unsupported()
    const items: Value[] = []
    for (const item of list.items) {
      const ref = reference(item)
      if (ref === undefined || refs.has(ref)) return unsupported()
      const object = file.resolve(ref)
      if (isRefusal(object)) return object
      const saved = object.fields.get('/AODrawing')
      if (saved === undefined) {
        items.push(item)
        continue
      }
      const figure = metadata(saved)
      const ap = object.fields.get('/AP')
      const appearance = typeof ap === 'object' && ap.kind === 'dictionary' ? reference(ap.fields.get('/N')) : undefined
      if (
        figure === undefined ||
        entries.has(figure.id) ||
        figure.target !== pageId(page.id) ||
        figure.sheet.unit !== page.unit ||
        ![0, 90, 180, 270].includes(figure.sheet.angle) ||
        !fits(figure) ||
        appearance === undefined ||
        refs.has(appearance) ||
        isRefusal(file.resolve(appearance))
      )
        return invalid()
      const { bounds } = geometry(figure)
      if (bounds.left < page.left || bounds.bottom < page.bottom || bounds.right > page.right || bounds.top > page.top)
        return unsupported()
      const expected = objects({ figure }, appearance)
      const matches = (key: string, body: string) => {
        const raw = file.raw(key)
        return raw !== undefined && latin(raw) === key.slice(0, -1) + 'obj\n' + body + '\nendobj'
      }
      if (!matches(ref, expected.annotation) || !matches(appearance, expected.form)) return invalid()
      entries.set(figure.id, { figure, annotation: ref, appearance })
      if (!bounded(entries)) return unsupported()
      refs.add(ref)
      refs.add(appearance)
    }
    remaining.push({ ...page, annotations: { kind: 'array', items } })
  }
  return { entries, remaining }
}
export function writeDrawings(bytes: Uint8Array | Refusal, pages: readonly Sheet[], before: Figures, after: Figures) {
  return writeAnnotations(bytes, pages, before, after, (item) => item.figure.target, objects)
}
