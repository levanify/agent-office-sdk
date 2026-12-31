import { Result } from 'effect'
import { readAs, isRefusal, type Refusal } from '@office/core'
import { pageId } from '../model/outline.ts'
import { rows } from '../model/text-flow.ts'
import { fits, Story, type Stories, type TextReader } from '../model/text-box.ts'
import { invalid, latin, reference, unsupported, type ObjectFile, type PdfObject } from './objects.ts'
import { operators, readStory } from './story-stream.ts'
import type { Sheet } from './page-tree.ts'

type Id = ReturnType<typeof pageId>
export interface Slot {
  readonly width: number
  readonly height: number
  readonly prefix: string
}
export interface TextPages extends TextReader {
  readonly imagePages: ReadonlySet<Id>
  readonly bold: string | undefined
  readonly courier: string | undefined
  readonly slots: ReadonlyMap<Id, Slot>
}

function slot(page: Sheet, { fields, stream }: PdfObject): Slot | undefined {
  const parent = reference(fields.get('/Parent'))
  if (
    parent === undefined ||
    stream !== undefined ||
    page.groups.size > 0 ||
    (page.angle !== 0 && !fields.has('/AOImages') && !fields.has('/AOBox')) ||
    page.unit !== 1
  )
    return undefined
  if (![page.left, page.top, page.bottom, page.right].every(Number.isInteger)) return undefined
  if (!fields.has('/AOBox') && !fields.has('/AOImages')) {
    const resources = page.resources
    if (
      page.contents !== undefined ||
      (resources !== undefined &&
        !(typeof resources === 'object' && resources.kind === 'dictionary' && resources.fields.size === 0))
    )
      return undefined
  }
  let prefix = `<< /Type /Page /Parent ${parent}`
  for (const [key, value] of fields) {
    if (['/Type', '/Parent', '/Contents', '/AOBox', '/AOWrap', '/AOImages', '/Resources'].includes(key)) continue
    if ((key === '/Rotate' || key === '/UserUnit') && typeof value === 'number' && Number.isSafeInteger(value))
      prefix += ` ${key} ${value}`
    else if (typeof value === 'object' && value.kind === 'array') {
      const items: (number | string)[] = []
      for (const item of value.items) {
        if (key === '/Annots' && typeof item === 'string' && reference(item) !== undefined) items.push(item)
        else if ((key === '/MediaBox' || key === '/CropBox') && typeof item === 'number' && Number.isInteger(item))
          items.push(item)
        else return undefined
      }
      if (items.length === 0 && key !== '/Annots') return undefined
      prefix += ` ${key} [${items.join(' ')}]`
    } else return undefined
  }
  return { prefix, width: page.right - page.left, height: page.top - page.bottom }
}

function courierFont(bold = false): string {
  const name = bold ? '/Courier-Bold' : '/Courier'
  return (
    '<< /Type /Font /Subtype /Type1 /BaseFont ' +
    name +
    ' /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 126 /Widths [' +
    Array.from({ length: 95 }, () => '600').join(' ') +
    '] /FontDescriptor << /Type /FontDescriptor /FontName ' +
    name +
    ' /Flags 33 /FontBBox [-23 -250 715 805] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 562 /StemV ' +
    (bold ? 106 : 51) +
    ' >> >>'
  )
}

function pageBody(space: Slot, story: Story, stream: string, font: string, bold: string | undefined): string {
  const { box, size } = story
  const wrap =
    story.fit === 'wrap'
      ? ' /AOWrap [' +
        rows(story)
          .flatMap((row, i) => (row.soft ? [i] : []))
          .join(' ') +
        ']'
      : ''
  const extra = bold === undefined ? '' : ' /AOB ' + bold
  return `${space.prefix} /AOBox [${box.x} ${box.y} ${box.width} ${box.height} ${size}]${wrap} /Resources << /Font << /AO ${font}${extra} >> >> /Contents ${stream} >>`
}

export function readTextPages(file: ObjectFile, pages: readonly Sheet[]): TextPages | Refusal {
  const slots = new Map<Id, Slot>(),
    stories = new Map<Id, Story>(),
    targets: Id[] = []
  let courier: string | undefined, bold: string | undefined
  const imagePages = new Set<Id>()
  const used = new Set<string>(),
    managed = new Set<string>()
  for (const page of pages) {
    const object = file.resolve(page.id)
    if (isRefusal(object)) return object
    const id = pageId(page.id),
      space = slot(page, object),
      marker = object.fields.get('/AOBox')
    const images = object.fields.has('/AOImages')
    if (images && (marker !== undefined || space === undefined)) return invalid()
    targets.push(id)
    if (space !== undefined) slots.set(id, space)
    const contents = page.contents
    for (const value of typeof contents === 'object' && contents.kind === 'array' ? contents.items : [contents]) {
      const ref = reference(value)
      if (ref === undefined) continue
      if (managed.has(ref) || ((marker !== undefined || images) && used.has(ref))) return invalid()
      used.add(ref)
    }
    const wrap = object.fields.get('/AOWrap')
    if (
      wrap !== undefined &&
      (marker === undefined || typeof wrap !== 'object' || wrap.kind !== 'array' || wrap.items.length >= 128)
    )
      return invalid()
    if (images) {
      const ref = reference(page.contents)
      if (ref === undefined) return invalid()
      managed.add(ref)
      imagePages.add(id)
    }
    if (marker === undefined) continue
    if (space === undefined || typeof marker !== 'object' || marker.kind !== 'array' || marker.items.length !== 5)
      return unsupported()
    const ref = reference(contents),
      raw = file.raw(page.id)
    if (ref === undefined || raw === undefined) return invalid()
    managed.add(ref)
    const content = file.resolve(ref)
    if (isRefusal(content)) return content
    if (content.fields.size !== 1 || content.stream === undefined || content.stream.length > 32768) return unsupported()
    const body = latin(content.stream),
      [x, y, width, height, size] = marker.items
    const soft = new Set<number>()
    for (const line of wrap?.items ?? []) {
      if (typeof line !== 'number' || !Number.isInteger(line) || line <= 0 || line >= 128) return invalid()
      soft.add(line)
    }
    const flow = wrap === undefined ? {} : { fit: 'wrap' }
    const story = readAs(Story, { box: { x, y, width, height }, size, ...flow, ...readStory(body, soft) })
    if (Result.isFailure(story) || !fits(space, story.success) || operators(page, story.success) !== body)
      return invalid()
    const resources = page.resources
    if (typeof resources !== 'object' || resources.kind !== 'dictionary') return unsupported()
    const fonts = resources.fields.get('/Font')
    if (typeof fonts !== 'object' || fonts.kind !== 'dictionary') return unsupported()
    const font = reference(fonts.fields.get('/AO'))
    const heavy = reference(fonts.fields.get('/AOB'))
    if (heavy !== undefined && heavy === font) return invalid()
    if (heavy === undefined && story.success.styles?.some((item) => item.weight === 'bold')) return invalid()
    for (const resource of [font, heavy]) {
      if (resource === undefined || (resource === font ? resource === courier : resource === bold)) continue
      const resolved = file.resolve(resource)
      if (isRefusal(resolved)) return resolved
      const definition = file.raw(resource)
      if (
        definition === undefined ||
        latin(definition) !== `${resource.slice(0, -1)}obj\n${courierFont(resource === heavy)}\nendobj`
      )
        return unsupported()
      if (resource === font) courier = resource
      else bold = resource
    }
    if (
      latin(raw) !==
      `${page.id.slice(0, -1)}obj\n${pageBody(space, story.success, ref, font ?? courierFont(), heavy)}\nendobj`
    )
      return unsupported()
    stories.set(id, story.success)
  }
  return { slots, stories, targets, courier, bold, imagePages }
}

export function textObjects(pages: readonly Sheet[], source: TextPages, stories: Stories, count: number) {
  const removed = new Set<string>(),
    replacements = new Map<string, string>(),
    added: string[] = []
  const font = source.courier ?? `${count + 1} 0 R`
  if (stories.size > 0 && source.courier === undefined) added.push(courierFont())
  let bold = source.bold
  if (
    bold === undefined &&
    [...stories.values()].some((story) => story.styles?.some((item) => item.weight === 'bold'))
  ) {
    added.push(courierFont(true))
    bold = String(count + added.length) + ' 0 R'
  }
  let remaining = 16 * 1024 * 1024
  for (const [i, page] of pages.entries()) {
    const id = source.targets[i]
    if (id === undefined) continue
    const story = stories.get(id),
      space = source.slots.get(id)
    if (story === undefined && source.stories.has(id)) {
      const stream = reference(page.contents)
      if (space === undefined || stream === undefined) return unsupported()
      replacements.set(page.id, space.prefix + ' /Resources << >> >>')
      removed.add(stream)
      continue
    }
    if (story === undefined || space === undefined) continue
    const body = operators(page, story),
      stream = `<< /Length ${body.length} >>\nstream\n${body}\nendstream`
    const ref = reference(page.contents)
    if (ref !== undefined) replacements.set(ref, stream)
    else added.push(stream)
    const dictionary = pageBody(space, story, ref ?? `${count + added.length} 0 R`, font, bold)
    remaining -= dictionary.length + stream.length
    if (remaining < 0) return unsupported()
    replacements.set(page.id, dictionary)
  }
  return { replacements, added, removed }
}
