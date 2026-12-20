import { isRefusal, refuse, type Refusal } from '@office/core'
import { pictureSize, type Instruction, type Media } from '@office/draw'
import { invalid, reference, type Dictionary, type Resolve, type Value } from './objects.ts'

function dictionary(value: Value | undefined, resolve: Resolve): Dictionary | Refusal {
  if (typeof value === 'object' && value.kind === 'dictionary') return value.fields
  const object = resolve(value)
  return isRefusal(object) ? object : object.fields
}

export function pageImages(resources: Value | undefined, resolve: Resolve) {
  const media = new Map<string, Media>()
  const image = (name: string): Instruction | Refusal => {
    const entries = dictionary(resources, resolve)
    if (isRefusal(entries)) return entries
    const objects = dictionary(entries.get('/XObject'), resolve)
    if (isRefusal(objects)) return objects
    const id = reference(objects.get(name))
    if (id === undefined) return invalid()
    if (!media.has(id)) {
      const object = resolve(id)
      if (isRefusal(object)) return object
      const { stream, fields } = object
      if (fields.get('/Subtype') !== '/Image' || fields.get('/Filter') !== '/DCTDecode' || fields.get('/BitsPerComponent') !== 8 || fields.get('/ColorSpace') !== '/DeviceRGB' || ['/Mask', '/SMask', '/Decode', '/DecodeParms', '/F'].some((key) => fields.has(key))) return refuse('unsupported', 'This reader supports unmasked RGB JPEG images')
      if (stream === undefined || stream.at(-2) !== 255 || stream.at(-1) !== 217) return invalid()
      const size = pictureSize(stream)
      if (size?.type !== 'image/jpeg' || size.across !== fields.get('/Width') || size.down !== fields.get('/Height')) return refuse('invalid', 'The PDF image and JPEG dimensions disagree')
      if (size.across * size.down > 16777216) return refuse('unsupported', 'This JPEG exceeds the image size limit')
      media.set(id, { bytes: stream.slice(), type: size.type })
    }
    return { kind: 'group', matrix: [1, 0, 0, -1, 0, 1], inside: [{ kind: 'picture', media: id, frame: { x: 0, y: 0, width: 1, height: 1 } }] }
  }
  return { image, media }
}
