import { clippedFace, faceBounds, plainFrame, scene, slideSelection, type BoardReader } from '@office/board'
import { isRefusal, OpenArtifact, refuse, type Refusal } from '@office/core'
import { deck, shapesOn, writeOffice, type DeckEdit } from '@office/deck'
import { shelfContext } from '@office/draw'
import type { OfficeSelection, Written } from '../artifacts/served-type.ts'

type Item = ReturnType<typeof scene>[number]
const invalid = () => refuse('invalid', 'Choose visible root frames at a scale that fits a widescreen slide')
const smaller = () => refuse('invalid', 'Export fewer Board frames or choose a smaller scale')
function selected(board: BoardReader, frames: readonly string[]) {
  const slides = new Map<string, Item[]>()
  const roots = new Map<string, Item[]>()
  const wanted = new Set(frames)
  for (const item of scene(board)) {
    if (item.hidden) continue
    const list = item.parent === null ? (wanted.has(item.id) ? [] : undefined) : roots.get(item.parent)
    if (list === undefined) continue
    if (item.parent === null) slides.set(item.id, list)
    roots.set(item.id, list)
    list.push(item)
  }
  return slides
}
function visible(item: Item, root: Item) {
  const p = item.paint
  if (p === null) return undefined
  const left = Math.max(p.left, root.x),
    top = Math.max(p.top, root.y)
  const right = Math.min(p.right, root.x + root.width),
    bottom = Math.min(p.bottom, root.y + root.height)
  if (right <= left || bottom <= top) return undefined
  const face = faceBounds({ ...item, ...item.local }, item.x, item.y)
  const clipped = left > face.left || top > face.top || right < face.right || bottom < face.bottom
  return { clipped, left, top, width: right - left, height: bottom - top }
}

export async function powerPoint(
  board: BoardReader,
  { title, copy, place, renderer }: OfficeSelection,
): Promise<Written | Refusal> {
  const request = slideSelection(place)
  if (isRefusal(request)) return request
  if (copy !== 'full' && copy !== 'clean')
    return refuse('invalid', 'Choose a PowerPoint copy without spreadsheet options')
  const { frames, scale } = request,
    slides = selected(board, frames)
  if (slides.size !== frames.length) return invalid()
  const output = new OpenArtifact(deck, deck.empty(title))
  const images = new Map<string, Uint8Array>(),
    notExact: string[] = []
  const context = { ...shelfContext(), upload: (id: string) => images.get(id) }
  const apply = (edits: readonly DeckEdit[]) => {
    const changed = output.request(edits, context, { now: context.now, fresh: 'no' })
    return 'refusal' in changed ? changed.refusal : undefined
  }
  let count = 0,
    pixels = 0
  for (const [index, id] of frames.entries()) {
    const members = slides.get(id),
      root = members?.[0]
    if (members === undefined || root === undefined) return invalid()
    const marginX = (output.reader.size.width - root.width * scale) / 2,
      marginY = (output.reader.size.height - root.height * scale) / 2
    if (marginX < 0 || marginY < 0 || root.width * scale < 0.1 || root.height * scale < 0.1) return invalid()
    const slide = 'Slide ' + String(index + 1),
      edits: DeckEdit[] = [{ edit: 'addSlide', layout: 'Blank', where: 'end' }]
    const children = new Map<string, string[]>(),
      names = new Map<string, string>()
    for (const item of members) {
      const area = visible(item, root)
      children.set(item.id, [])
      if (item.parent !== null) children.get(item.parent)?.push(item.id)
      if (area === undefined) continue
      if (++count * 2 + frames.length > 1000 || item.id.length > 200) return smaller()
      const name = item.id
      names.set(item.id, name)
      if (item.branches !== undefined) {
        if (notExact.length >= 200) return smaller()
        notExact.push(slide + ' · The mind map on ' + name + ' includes its root only.')
      }
      const style = item.style ?? plainFrame
      const size = style.size * scale
      if (item.artwork !== undefined || area.clipped || size < 1 || size > 4000 || scale > 1584) {
        const width = area.width * scale,
          height = area.height * scale
        if (width < 0.1 || height < 0.1) return invalid()
        if (renderer === undefined) return refuse('unsupported', 'The selected Board needs a picture renderer')
        pixels += Math.ceil(2 * width) * Math.ceil(2 * height)
        if (pixels > 60_000_000 || notExact.length >= 200) return smaller()
        const bounds = { x: area.left - item.x, y: area.top - item.y, width: area.width, height: area.height }
        const drawing = clippedFace({ ...item, ...item.local }, bounds, scale, renderer.fonts)
        if (isRefusal(drawing)) return drawing
        const image = await renderer.picture(drawing, 0)
        if (isRefusal(image)) return image
        const reason = item.artwork !== undefined ? 'Board artwork' : area.clipped ? 'clipping' : 'text or line size'
        notExact.push(slide + ' · ' + name + ' is a picture to preserve ' + reason + '.')
        images.set(name, image.bytes)
        edits.push({
          edit: 'addPicture',
          at: slide,
          name,
          upload: name,
          description: 'Board frame ' + name,
          position: {
            x: marginX + (area.left - root.x) * scale,
            y: marginY + (area.top - root.y) * scale,
            width,
            height,
          },
        })
      } else {
        const width = item.width * scale,
          height = item.height * scale
        if (width < 0.1 || height < 0.1) return invalid()
        edits.push({
          edit: 'addShape',
          kind: style.preset === 'diamond' ? 'diamond' : 'rect',
          slide,
          name,
          text: item.label,
          position: {
            x: marginX + (item.x - root.x) * scale,
            y: marginY + (item.y - root.y) * scale,
            width,
            height,
            rotation: item.style?.degrees ?? 0,
            flipH: false,
            flipV: false,
          },
          look: {
            fill: style.fill,
            line: { colour: '#44566c', width: scale },
            textBox: { fit: 'none', anchor: 'middle', wrap: true, inset: { left: 0, right: 0, top: 0, bottom: 0 } },
          },
          textStyle: { font: 'Arial', colour: style.colour, size, bold: style.bold, italic: style.italic },
          paragraphStyle: { align: 'centre' },
        })
      }
    }
    if (members.some((item) => item.entity === 'sequence' && names.has(item.id))) {
      if (notExact.length >= 200) return smaller()
      notExact.push(slide + ' · Sequence lifelines are omitted from this frame export.')
    }
    if (Array.from(board.edges.values()).some((edge) => names.has(edge.from.id) || names.has(edge.to.id))) {
      if (notExact.length >= 200) return smaller()
      notExact.push(slide + ' · Board connectors are omitted from this frame export.')
    }
    const refused = apply(edits)
    if (refused !== undefined) return refused
    images.clear()
    const path = output.reader.slides[index]?.path
    if (path === undefined) throw Error('Missing added slide')
    for (const member of members.toReversed()) {
      const direct = children.get(member.id) ?? []
      if (direct.length === 0) continue
      const group = [member.id, ...direct].flatMap((child) => names.get(child) ?? [])
      if (group.length < 2) {
        const only = group[0]
        if (only !== undefined) names.set(member.id, only)
        continue
      }
      const error = apply([{ edit: 'groupShapes', group: true, shapes: group.map((name) => slide + '/' + name) }])
      if (error !== undefined) return error
      const found = shapesOn(output.reader.tree(path))
      const parent = found.find((item) => item.name === group[0])?.groups[0]
      const name = found.find((item) => item.element === parent)?.name
      if (name === undefined) throw Error('Missing Board group')
      names.set(member.id, name)
    }
  }
  const file = writeOffice(output.reader, { copy, format: 'office', place: undefined, title })
  return isRefusal(file) || notExact.length === 0 ? file : { ...file, notExact }
}
