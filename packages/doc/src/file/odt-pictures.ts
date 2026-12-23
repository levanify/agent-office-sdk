import { isRefusal } from '@office/core'
import { child, childrenOf, element, elementsOf, textOf, type Element, type Relation } from '@office/ooxml'
import { sharedName } from '../model/ids.ts'
import { relationTypes, type Part } from '../model/parts.ts'
import { inlinePicture } from '../model/picture-drawing.ts'
import { uploadedPicture, type NewPicture } from '../model/picture-size.ts'
import { length } from './odt-looks.ts'
import { badOdt, type OdtParts } from './odt-package.ts'

export class Relations {
  readonly path: string
  readonly #all: Map<string, Relation>
  constructor(path: string, before: readonly Relation[] = []) {
    this.path = path
    this.#all = new Map(before.map((relation) => [`${relation.type} ${relation.target}`, relation]))
  }
  get all(): readonly Relation[] {
    return [...this.#all.values()]
  }
  relate(type: string, target: string, external: boolean): string {
    const key = `${type} ${target}`,
      there = this.#all.get(key)
    if (there !== undefined) return there.id
    const id = `r${sharedName(`${this.path} ${key}`)}`
    this.#all.set(key, { id, type, target, external })
    return id
  }
}
const largest = 100_000_000
export class OdtPictures {
  readonly #parts = new Map<string, Part>()
  readonly #bytes: OdtParts['bytes']
  readonly #note: (text: string) => void
  readonly #read = new Map<string, { readonly picture: NewPicture; readonly path: string } | undefined>()
  #left = largest
  #count = 0
  constructor(bytes: OdtParts['bytes'], note: (text: string) => void) {
    this.#bytes = bytes
    this.#note = note
  }
  get parts(): ReadonlyMap<string, Part> {
    return this.#parts
  }
  run(frame: Element, to: Relations): Element | undefined {
    const found = childrenOf(frame, 'draw:image')
      .map((image) => this.#stored(image.attributes['xlink:href'] ?? ''))
      .find((stored) => stored !== undefined)
    if (found === undefined) return undefined
    const { picture, path } = found,
      size = (name: string, own: number): number => {
        const said = length(frame.attributes[name])
        return said === undefined || said <= 0 ? Math.min(1000, own) : said
      },
      words = (name: string): string => textOf(child(frame, name)).slice(0, 2000),
      number = String(++this.#count)
    const description = words('svg:desc')
    return element('w:r', {}, [
      inlinePicture({
        relation: to.relate(relationTypes.image, path, false),
        number,
        name: `Picture ${number}`,
        description: description === '' ? words('svg:title') : description,
        width: size('svg:width', picture.width),
        height: size('svg:height', picture.height),
        turned: 0,
      }),
    ])
  }
  has(frame: Element): boolean {
    return elementsOf(frame).some((e) => e.name === 'draw:image')
  }
  #stored(target: string) {
    const name = target.replace(/^\.\//, '')
    if (this.#read.has(name)) return this.#read.get(name)
    const made = this.#load(name)
    this.#read.set(name, made)
    return made
  }
  #load(name: string) {
    const bytes = /^[\w-]+\/[^:]+$/.test(name) && !name.split('/').includes('..') ? this.#bytes(name) : undefined
    if (bytes === undefined) {
      this.#note('Linked or missing pictures were left out. Nothing was loaded from outside the file.')
      return undefined
    }
    this.#left -= bytes.length
    if (this.#left < 0) badOdt('Too many picture bytes')
    const picture = uploadedPicture({ upload: () => bytes }, name)
    if (isRefusal(picture)) {
      this.#note('Pictures other than PNG, JPEG and GIF were left out.')
      return undefined
    }
    const path = `word/media/odt${this.#parts.size + 1}.${picture.ending}`
    this.#parts.set(path, { type: picture.type, relations: [], content: { kind: 'bytes', bytes } })
    return { picture, path }
  }
}
