import { Labels, numberedPages } from '../model/bates.ts'
import { markedPages, Stamps, type Markings } from '../model/watermark.ts'
import { matrix, markImages, withMarks } from './watermark-content.ts'
import { Result, Schema } from 'effect'
import { taking, readAs, isRefusal, refuse, type Refusal } from '@office/core'
import { labels, runningText, Template, validateTemplate } from '../model/page-furniture.ts'
import { dimensions } from '../model/page-space.ts'
import { decode, encode } from './pdf-string.ts'
import { literal } from './inserted-pages.ts'
import { writeObjects } from './save-pdf.ts'
import { pageTree, type Sheet } from './page-tree.ts'
import {
  dictionary,
  reference,
  unsupported,
  invalid,
  openObjects,
  type Dictionary,
  type ObjectBody,
  type ObjectFile,
  type Value,
} from './objects.ts'

const savedMarks = taking({ template: Schema.NullOr(Template), watermarks: Stamps, bates: Schema.optional(Labels) })
const stored = Schema.Union([Template, savedMarks])
export function runningPages(
  original: readonly Sheet[],
  { template, watermarks, bates }: Markings,
): readonly Sheet[] | Refusal {
  const numbered = numberedPages(original, bates)
  if (isRefusal(numbered)) return numbered
  const pages = markedPages(numbered, watermarks)
  if (isRefusal(pages)) return pages
  if (template === null) return pages
  const issue = validateTemplate(
    template,
    pages.map((page) => page.id),
  )
  if (issue !== undefined) return issue
  const { header, footer, number } = template
  if (header === '' && footer === '') return invalid()
  const selected = template.pages === 'all' ? undefined : new Set<string>(template.pages)
  const details = Object.freeze({ header, footer, number, all: selected === undefined })
  return pages.map((page, index) =>
    selected?.has(page.id) === false
      ? page
      : { ...page, running: Object.freeze({ template: details, ...runningText(template, index, pages.length) }) },
  )
}

function originalBodies(file: ObjectFile, count: number) {
  if (
    file.trailer.size !== 2 ||
    file.trailer.get('/Size') !== file.count + 1 ||
    count < 1 ||
    count > file.count ||
    !Number.isSafeInteger(count)
  )
    return unsupported()
  const bodies: ObjectBody[] = []
  let remaining = file.bytes.length
  for (let i = 1; i <= count; i++) {
    const generation = file.free.get(i)
    if (generation !== undefined) {
      bodies.push({ generation })
      continue
    }
    const id = i + ' 0 R'
    if (isRefusal(file.resolve(id))) return unsupported()
    const raw = file.raw(id)
    if (raw === undefined || raw.length > remaining) return invalid()
    remaining -= raw.length
    bodies.push(raw)
  }
  function body(id: string, source: string) {
    return Uint8Array.from(id.slice(0, -1) + 'obj\n' + source + '\nendobj', (letter) => letter.charCodeAt(0))
  }
  function stream(text: string) {
    const id = bodies.length + 1 + ' 0 R'
    bodies.push(body(id, '<< /Length ' + text.length + ' >>\nstream\n' + text + '\nendstream'))
    return id
  }

  function replace(id: string, fields: Dictionary) {
    const source = literal(dict(fields))
    const index = Number.parseInt(id, 10) - 1
    if (source === undefined || index < 0 || index >= bodies.length) return unsupported()
    bodies[index] = body(id, source)
    return bodies[index].length
  }
  return { stream, replace, save: () => writeObjects(file, bodies) }
}
const dict = (fields: Dictionary): Value => ({ kind: 'dictionary', fields })
function resources(file: ObjectFile, page: Sheet) {
  const base = page.resources === undefined ? new Map<string, Value>() : dictionary(page.resources, file.resolve)
  if (isRefusal(base)) return base
  const fonts = base.has('/Font') ? dictionary(base.get('/Font'), file.resolve) : new Map<string, Value>()
  if (isRefusal(fonts) || fonts.has('/AOH')) return unsupported()
  const courier = dict(
    new Map([
      ['/Type', '/Font'],
      ['/Subtype', '/Type1'],
      ['/BaseFont', '/Courier'],
      ['/Encoding', '/WinAnsiEncoding'],
    ]),
  )
  return new Map(base).set('/Font', dict(new Map(fonts).set('/AOH', courier)))
}
function overlay(page: Sheet) {
  let lines = '\nQ\nq\n'
  if (
    (page.running !== undefined && dimensions(page).height < 30) ||
    (page.bates !== undefined && dimensions(page).height < 42)
  )
    return refuse('invalid', 'Choose a taller page for the running text')
  for (const { text, x, y } of labels(page)) {
    if (x < 3) return refuse('invalid', 'Shorten the running text to fit the page')
    const placement = matrix(page, x, y)
    if (placement.some((n) => !Number.isFinite(n) || Math.abs(n) > 10000000)) return unsupported()
    const location = placement.map((number) => number.toFixed(9)).join(' ')
    lines += 'BT /AOH 9 Tf ' + location + ' Tm (' + text.replaceAll(/[()\\]/g, '\\$&') + ') Tj ET\n'
  }
  return lines + 'Q\n'
}
function encodedSettings(settings: string): Value {
  if (settings.length <= 200) return encode(settings)
  const items: string[] = []
  for (let i = 0; i < settings.length; i += 200) items.push(encode(settings.slice(i, i + 200)))
  return { kind: 'array', items }
}
function decodedSettings(value: Value | undefined) {
  if (typeof value === 'string') return decode(value)
  if (typeof value !== 'object' || value.kind !== 'array' || value.items.length > 768) return undefined
  const chunks = value.items.map((item) => decode(item))
  return chunks.includes(undefined) ? undefined : chunks.join('')
}
function draw(file: ObjectFile, markings: Markings) {
  const { template, watermarks } = markings
  if (new Set(watermarks.map((stamp) => stamp.layer)).size !== watermarks.length) return invalid()
  const saved = watermarks.length === 0 && markings.bates === undefined ? template : markings
  const root = file.resolve(file.root)
  if (
    isRefusal(root) ||
    root.stream !== undefined ||
    [...root.fields.keys()].some((key) => !['/Type', '/Pages', '/Outlines', '/OCProperties', '/Dests'].includes(key))
  )
    return unsupported()
  const tree = pageTree(file.root, file.resolve, new Map())
  if (isRefusal(tree)) return tree
  const pages = runningPages(tree.pages, markings)
  if (isRefusal(pages)) return pages
  const images = markImages(file, tree.pages, watermarks)
  if (isRefusal(images)) return images
  const bodies = originalBodies(file, file.count)
  if (isRefusal(bodies)) return bodies
  const catalog = new Map(root.fields)
    .set('/AORunning', encodedSettings(JSON.stringify(saved)))
    .set('/AOOriginalCount', file.count)
  const size = bodies.replace(file.root, catalog)
  if (isRefusal(size)) return size
  let remaining = 16 * 1024 * 1024 - size
  for (const page of pages) {
    if (page.running === undefined && page.watermarks === undefined && page.bates === undefined) continue
    const source = file.resolve(page.id)
    if (isRefusal(source) || source.stream !== undefined || source.fields.has('/AOOriginal')) return unsupported()
    const res = resources(file, page)
    if (isRefusal(res)) return res
    const marksOnPage = withMarks(file, page, res, images)
    if (isRefusal(marksOnPage)) return marksOnPage
    const marks = overlay(page)
    if (isRefusal(marks)) return marks
    const contents = page.contents
    const items =
      contents === undefined
        ? []
        : typeof contents === 'object' && contents.kind === 'array'
          ? contents.items
          : [contents]
    if (items.some((item) => reference(item) === undefined)) return unsupported()
    const first = bodies.stream(marksOnPage.background + 'q\n'),
      last = bodies.stream(marks + marksOnPage.foreground)
    const previous = new Map([...source.fields].filter(([key]) => key === '/Contents' || key === '/Resources'))
    const fields = new Map(source.fields)
    fields
      .set('/AOOriginal', dict(previous))
      .set('/Resources', marksOnPage.resources)
      .set('/Contents', { kind: 'array', items: [first, ...items, last] })
    const length = bodies.replace(page.id, fields)
    if (isRefusal(length)) return length
    remaining -= length + marks.length + marksOnPage.background.length + marksOnPage.foreground.length
    if (remaining < 0) return unsupported()
  }
  return bodies.save()
}
export function withRunning(bytes: Uint8Array | Refusal, markings: Markings) {
  if (
    (markings.template === null && markings.watermarks.length === 0 && markings.bates === undefined) ||
    isRefusal(bytes)
  )
    return bytes
  const file = openObjects(bytes)
  return isRefusal(file) ? file : draw(file, markings)
}

function restore(file: ObjectFile, fields: Dictionary, count: number) {
  const bodies = originalBodies(file, count)
  if (isRefusal(bodies)) return bodies
  const catalog = new Map(fields)
  catalog.delete('/AORunning')
  catalog.delete('/AOOriginalCount')
  const length = bodies.replace(file.root, catalog)
  if (isRefusal(length)) return length
  const tree = pageTree(file.root, file.resolve, new Map())
  if (isRefusal(tree)) return tree
  for (const page of tree.pages) {
    const object = file.resolve(page.id)
    if (isRefusal(object)) return object
    const previous = object.fields.get('/AOOriginal')
    if (previous === undefined) continue
    if (typeof previous !== 'object' || previous.kind !== 'dictionary') return invalid()
    const fields = new Map(object.fields)
    fields.delete('/AOOriginal')
    for (const key of ['/Contents', '/Resources']) {
      const value = previous.fields.get(key)
      if (value === undefined) fields.delete(key)
      else fields.set(key, value)
    }
    const size = bodies.replace(page.id, fields)
    if (isRefusal(size)) return size
  }
  const bytes = bodies.save()
  return isRefusal(bytes) ? bytes : openObjects(bytes)
}

export function openRunning(bytes: Uint8Array) {
  const file = openObjects(bytes)
  if (isRefusal(file)) return file
  const root = file.resolve(file.root)
  if (isRefusal(root)) return root
  const code = root.fields.get('/AORunning'),
    count = root.fields.get('/AOOriginalCount')
  if (code === undefined && count === undefined)
    return { file, markings: { template: null, watermarks: Schema.decodeUnknownSync(Stamps)([]) } }
  if (typeof count !== 'number') return invalid()
  const raw = decodedSettings(code)
  if (raw === undefined) return invalid()
  let parsed
  try {
    parsed = readAs(stored, JSON.parse(raw))
  } catch (reason) {
    if (reason instanceof SyntaxError) return refuse('invalid', 'Malformed PDF running text template')
    throw reason
  }
  if (Result.isFailure(parsed)) return invalid()
  const restored = restore(file, root.fields, count)
  if (isRefusal(restored)) return restored
  const markings =
    'watermarks' in parsed.success
      ? parsed.success
      : { template: parsed.success, watermarks: Schema.decodeUnknownSync(Stamps)([]) }
  const expected = draw(restored, markings)
  if (
    isRefusal(expected) ||
    expected.length !== bytes.length ||
    expected.some((value, index) => bytes[index] !== value)
  )
    return invalid()
  return { file: restored, markings }
}
