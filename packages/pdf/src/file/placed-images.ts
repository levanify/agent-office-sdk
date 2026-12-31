import { Result, Schema } from 'effect'
import { imageClip, imageMatrix, withinCrop } from '../model/image-geometry.ts'
import { readAs, Amount, isRefusal, type Refusal } from '@office/core'
import { fromBase64 } from '@office/draw'
import { fitsPixels, imageAsset, ImageId, type Asset, type ImageReader, type Picture } from '../model/placed-image.ts'
import { Frame } from '../model/text-box.ts'
import { invalid, latin, reference, unsupported, type ObjectFile } from './objects.ts'
import type { Sheet } from './page-tree.ts'
import type { TextPages } from './text-boxes.ts'
const readAmount = Schema.decodeUnknownSync(Amount)

export interface PageData extends TextPages {
  readonly images: ImageReader['images']
  readonly imageRefs: ReadonlyMap<string, string>
}

function pageData(
  prefix: string,
  items: readonly Picture[],
  refs: ReadonlyMap<string, string>,
  stream: string,
): string {
  const list = items
    .map(
      ({ id, box, angle, clip }) =>
        '[/' +
        id +
        ' ' +
        [
          box.x,
          box.y,
          box.width,
          box.height,
          ...(clip === undefined
            ? angle !== undefined && angle !== 0
              ? [angle]
              : []
            : [angle ?? 0, clip.x, clip.y, clip.width, clip.height]),
        ].join(' ') +
        ']',
    )
    .join(' ')
  const names = items.map(({ id, asset }) => '/' + id + ' ' + refs.get(asset.data)).join(' ')
  return prefix + ' /AOImages [' + list + '] /Resources << /XObject << ' + names + ' >> >> /Contents ' + stream + ' >>'
}

function operations(page: Sheet, items: readonly Picture[]): string {
  return items
    .map((item) => {
      const { id } = item,
        matrix = imageMatrix(page, item)
      const clip = imageClip(item)
      const mask =
        clip === undefined
          ? ''
          : [clip.x, 1 - clip.y - clip.height, clip.width, clip.height]
              .map((n) => String(Number(n.toFixed(9))))
              .join(' ') + ' re W n '
      return 'q ' + matrix.join(' ') + ' cm ' + mask + '/' + id + ' Do Q'
    })
    .join('\n')
}

function imageBody(asset: Asset, bytes: Uint8Array): string {
  return (
    '<< /Type /XObject /Subtype /Image /Filter /DCTDecode /Width ' +
    asset.pixels.width +
    ' /Height ' +
    asset.pixels.height +
    ' /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length ' +
    bytes.length +
    ' >>\nstream\n' +
    latin(bytes) +
    '\nendstream'
  )
}

export function readPictures(file: ObjectFile, pages: readonly Sheet[], text: TextPages): PageData | Refusal {
  const images = new Map<ImageId, Picture>(),
    imageRefs = new Map<string, string>(),
    assets = new Map<string, Asset>()
  let remaining = 4 * 1024 * 1024
  for (const [i, page] of pages.entries()) {
    const target = text.targets[i]
    if (target === undefined || !text.imagePages.has(target)) continue
    const space = text.slots.get(target),
      ref = reference(page.contents),
      raw = file.raw(page.id)
    if (space === undefined || ref === undefined || raw === undefined) return invalid()
    const object = file.resolve(page.id),
      stream = file.resolve(ref)
    if (
      isRefusal(object) ||
      isRefusal(stream) ||
      stream.stream === undefined ||
      stream.fields.size !== 1 ||
      stream.stream.length > 32768
    )
      return invalid()
    const entries = object.fields.get('/AOImages'),
      resources = page.resources
    if (
      typeof entries !== 'object' ||
      entries.kind !== 'array' ||
      entries.items.length === 0 ||
      entries.items.length + images.size > 128
    )
      return invalid()
    if (typeof resources !== 'object' || resources.kind !== 'dictionary') return invalid()
    const names = resources.fields.get('/XObject')
    if (typeof names !== 'object' || names.kind !== 'dictionary') return invalid()
    const items: Picture[] = []
    for (const entry of entries.items) {
      if (typeof entry !== 'object' || entry.kind !== 'array' || ![5, 6, 10].includes(entry.items.length))
        return invalid()
      const [name, x, y, width, height, angle = 0] = entry.items
      if (typeof angle !== 'number' || angle < 0 || angle >= 360 || angle !== Number(angle.toFixed(6))) return invalid()
      if (typeof name !== 'string' || !name.startsWith('/')) return invalid()
      const address = reference(names.fields.get(name)),
        id = readAs(ImageId, name.slice(1)),
        box = readAs(Frame, { x, y, width, height })
      if (Result.isFailure(id) || images.has(id.success) || address === undefined || Result.isFailure(box))
        return invalid()
      if (box.success.x + box.success.width > space.width || box.success.y + box.success.height > space.height)
        return invalid()
      let asset = assets.get(address)
      if (asset === undefined) {
        const image = file.resolve(address),
          source = file.raw(address)
        if (isRefusal(image) || image.stream === undefined || source === undefined) return invalid()
        remaining -= image.stream.length
        if (remaining < 0) return unsupported()
        asset = imageAsset(image.stream)
        if (asset === undefined || imageRefs.has(asset.data)) return invalid()
        if (latin(source) !== address.slice(0, -1) + 'obj\n' + imageBody(asset, image.stream) + '\nendobj')
          return invalid()
        assets.set(address, asset)
        imageRefs.set(asset.data, address)
      }
      const [, , , , , , left, top, across, down] = entry.items
      const clip = readAs(
        Schema.optional(Frame),
        entry.items.length === 10 ? { x: left, y: top, width: across, height: down } : undefined,
      )
      if (Result.isFailure(clip) || (clip.success !== undefined && !fitsPixels(clip.success, asset.pixels)))
        return invalid()
      const item: Picture = {
        id: id.success,
        target,
        box: box.success,
        asset,
        angle: readAmount(angle),
        ...(clip.success === undefined ? {} : { clip: clip.success }),
      }
      if (!withinCrop(item, space)) return invalid()
      images.set(id.success, item)
      items.push(item)
    }
    if (latin(stream.stream) !== operations(page, items)) return invalid()
    if (latin(raw) !== page.id.slice(0, -1) + 'obj\n' + pageData(space.prefix, items, imageRefs, ref) + '\nendobj')
      return invalid()
  }
  return { ...text, images, imageRefs }
}

export function pictureObjects(pages: readonly Sheet[], source: PageData, state: ImageReader, count: number) {
  const removed = new Set<string>(source.imageRefs.values())
  const refs = new Map(source.imageRefs),
    added: string[] = [],
    replacements = new Map<string, string>()
  const byPage = new Map<Picture['target'], Picture[]>()
  for (const item of state.images.values()) {
    const { asset, target } = item
    const existing = refs.get(asset.data)
    if (existing !== undefined) removed.delete(existing)
    else {
      added.push(imageBody(asset, fromBase64(asset.data)))
      refs.set(asset.data, String(count + added.length) + ' 0 R')
    }
    const items = byPage.get(target) ?? []
    items.push(item)
    byPage.set(target, items)
  }
  for (const [index, page] of pages.entries()) {
    const target = source.targets[index]
    if (target === undefined) continue
    const items = byPage.get(target),
      space = source.slots.get(target)
    if (space === undefined) continue
    if (items === undefined) {
      if (source.imagePages.has(target)) {
        const stream = reference(page.contents)
        if (stream === undefined) return unsupported()
        replacements.set(page.id, space.prefix + ' /Resources << >> >>')
        removed.add(stream)
      }
      continue
    }
    const body = operations(page, items),
      stream = '<< /Length ' + body.length + ' >>\nstream\n' + body + '\nendstream'
    const ref = reference(page.contents)
    if (ref === undefined) added.push(stream)
    else replacements.set(ref, stream)
    replacements.set(page.id, pageData(space.prefix, items, refs, ref ?? String(count + added.length) + ' 0 R'))
  }
  return { added, replacements, removed }
}
