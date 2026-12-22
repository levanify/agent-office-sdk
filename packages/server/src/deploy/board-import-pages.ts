import { board, type BoardEdit } from '@office/board'
import { OpenArtifact, isRefusal, refuse, type Refusal } from '@office/core'
import { freshId } from '../store/together/transaction.ts'
import { shelfContext } from '@office/draw'
import type { ImportPages } from '../artifacts/served-type.ts'
import { importSource } from './board-import-source.ts'

const smaller = () => refuse('invalid', 'Choose fewer pages or smaller page sizes')
export const importPages: ImportPages = async (source, renderer) => {
  const output = new OpenArtifact(board, board.empty(source.title)),
    notes = new Set<string>()
  const files = new Map(source.files.map((file) => [file.id, file]))
  const readers = new Map<string, ReturnType<typeof importSource>>()
  let pixels = 0,
    count = 0,
    bytes = 0
  const context = { ...shelfContext(), ids: { next: () => freshId('x').slice(2) } }
  function add(edit: BoardEdit, image?: Uint8Array): string | Refusal {
    if (++count > 1000) return smaller()
    const change = output.request([edit], { ...context, upload: () => image }, { now: context.now, fresh: 'no' })
    if ('refusal' in change) return change.refusal
    const id = Array.from(output.reader.frames.keys()).at(-1)
    if (id === undefined) throw Error('Board frame creation failed')
    return id
  }
  for (const { file = source.from, page, x, y, scale, mode } of source.pages) {
    const input = files.get(file)
    if (!input) return refuse('invalid', 'Supply the uploaded source for this page')
    const read = readers.get(file) ?? importSource(input, renderer.fonts)
    if (isRefusal(read)) return read
    readers.set(file, read)
    const result = read(page, mode === 'editable')
    if (isRefusal(result)) return result
    const { label, drawing, media, parts } = result
    const width = drawing.width * scale,
      height = drawing.height * scale
    if (mode === 'backdrop') {
      pixels += Math.ceil(drawing.width * 2) * Math.ceil(drawing.height * 2)
      if (pixels > 60_000_000 || drawing.width > 8000 || drawing.height > 8000) return smaller()
      const image = await renderer.picture({ count: 1, page: (i) => (i === 0 ? drawing : undefined), media }, 0)
      if (isRefusal(image)) return image
      bytes += image.bytes.length
      if (bytes > 16 * 1024 * 1024) return smaller()
      const id = add({ edit: 'insertPicture', upload: 'rendered', x, y, width, label }, image.bytes)
      if (isRefusal(id)) return id
      const lock = add({ edit: 'lockFrame', id, locked: true })
      if (isRefusal(lock)) return lock
      notes.add(label + ' is a locked picture backdrop. Unlock it to move it. Text is not editable.')
      for (const note of image.notExact) notes.add(label + ' · ' + note)
    } else {
      if (parts.length === 0 || parts.length > 256)
        return refuse('unsupported', 'Choose backdrop for a page without convertible text')
      const parent = add({ edit: 'addFrame', x, y, width, height, label, clip: true })
      if (isRefusal(parent)) return parent
      for (const part of parts) {
        if (
          part.label.trim().length === 0 ||
          part.x < 0 ||
          part.y < 0 ||
          part.width <= 0 ||
          part.height <= 0 ||
          part.x + part.width > drawing.width ||
          part.y + part.height > drawing.height
        )
          return refuse('unsupported', 'Choose backdrop for empty or clipped text')
        const id = add({
          edit: 'addFrame',
          x: x + part.x * scale,
          y: y + part.y * scale,
          width: part.width * scale,
          height: part.height * scale,
          label: part.label,
          clip: true,
        })
        if (isRefusal(id)) return id
        const placed = add({ edit: 'reparentFrame', id, parent })
        if (isRefusal(placed)) return placed
      }
      notes.add(label + ' has editable text in Board frames. Fonts, styles and background are not retained.')
    }
    for (const note of drawing.notExact) notes.add(label + ' · ' + note)
  }
  return { snapshot: output.save(), notes: [...notes] }
}
