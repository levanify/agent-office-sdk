import { ownKey } from './annotations.ts'
import type { PdfiumFile } from './open.ts'
import { listItems, nested, numberIn, storedFields, withReferences, wordsAsText, wordsIn } from './stored-fields.ts'
import { bytesOf, latin, storedObjects } from './stored-objects.ts'

type Fields = ReadonlyMap<string, string>
type Changes = Readonly<Record<string, string | undefined>>
interface Stored {
  readonly fields: Fields | undefined
  readonly text: string
  readonly rest: Uint8Array
}

const shortHead = 4096
const ownName = `/${ownKey}`
const inherited = ['/Resources', '/MediaBox', '/CropBox', '/Rotate'] as const
const layerLists = ['/ON', '/OFF', '/Order', '/RBGroups', '/Locked'] as const

function read(body: Uint8Array): Stored {
  const whole = body.length > shortHead ? storedFields(latin(body.subarray(0, shortHead))) : undefined
  const text = whole === undefined ? latin(body) : ''
  const found = whole ?? storedFields(text)
  if (found === undefined)
    return {
      fields: undefined,
      text: text.replace(/^\d+ \d+ obj\s*/, '').replace(/\s*endobj\s*$/, ''),
      rest: new Uint8Array(),
    }
  const from = (whole === undefined ? text.length : shortHead) - found.end.length + 2
  return { fields: found.fields, text: '', rest: body.subarray(from) }
}

const textOf = (fields: ReadonlyMap<string, string>): string =>
  `<<${Array.from(fields, ([key, value]) => `${key} ${value}`).join(' ')}>>`
const listOf = (items: readonly string[]): string => `[${items.join(' ')}]`

function revised(fields: Fields, changes: Changes): Fields {
  const next = new Map(fields)
  for (const [key, value] of Object.entries(changes))
    if (value === undefined) next.delete(key)
    else next.set(key, value)
  return next
}

export class CopiedPages {
  readonly #bodies = new Map<number, Uint8Array>()
  readonly #pages: number[] = []
  readonly #fields: number[] = []
  readonly #names = new Set<string>()
  readonly #fonts = new Map<string, string>()
  readonly #layers = new Map<string, readonly string[]>()
  #next = 3
  #sources = 0
  #lastMark = 0
  #omitted = 0

  get omitted(): number {
    return this.#omitted
  }

  add(file: PdfiumFile, indexes: readonly number[]): void {
    const { bodies, trailer } = storedObjects(file.bytes)
    const relabelled = this.#relabelling()
    const known = new Map<number, Stored>()
    const at = (number: number): Stored | undefined => {
      const body = bodies.get(number)
      if (body === undefined) return undefined
      const stored = known.get(number) ?? read(body)
      known.set(number, stored)
      return stored
    }
    const revise = (number: number | undefined, changes: Changes): void => {
      const stored = number === undefined ? undefined : at(number)
      if (number !== undefined && stored?.fields !== undefined)
        known.set(number, { ...stored, fields: revised(stored.fields, changes) })
    }
    const fieldsOf = (value: string | undefined): ReadonlyMap<string, string> => {
      const number = numberIn(value)
      return number === undefined ? nested(value) : (at(number)?.fields ?? new Map<string, string>())
    }
    const itemsOf = (value: string | undefined): readonly string[] => {
      const number = numberIn(value)
      return listItems(number === undefined ? value : at(number)?.text)
    }
    const every = file.pages.map(({ id }) => numberIn(id) ?? 0)
    const chosen = new Map(indexes.map((index) => [every[index] ?? 0, this.#reserve()]))
    const copies = new Map<number, number>()
    const waiting: number[] = []
    const swap = (number: number): number | undefined => {
      if (chosen.has(number) || every.includes(number)) return chosen.get(number)
      const done = copies.get(number)
      const type = done === undefined ? at(number)?.fields?.get('/Type') : undefined
      if (done !== undefined || type === '/Pages' || type === '/Catalog' || !bodies.has(number)) return done
      const next = this.#reserve()
      copies.set(number, next)
      waiting.push(number)
      return next
    }
    const targetOf = (link: ReadonlyMap<string, string>): number | undefined => {
      const action = fieldsOf(link.get('/A'))
      const dest = link.get('/Dest') ?? (action.get('/S') === '/GoTo' ? action.get('/D') : undefined)
      if (dest === undefined) return undefined
      const [first] = itemsOf(dest)
      if (first !== undefined) return numberIn(first)
      const page = file.names().get(wordsIn(dest))
      return page === undefined ? undefined : every[page - 1]
    }
    const keptLink = (number: number | undefined, link: Fields): boolean => {
      const target = targetOf(link)
      if (target === undefined) return true
      if (!chosen.has(target)) return false
      const dest = link.get('/Dest') ?? fieldsOf(link.get('/A')).get('/D')
      if (itemsOf(dest).length === 0) revise(number, { '/A': undefined, '/Dest': `[${target} 0 R /Fit]` })
      return true
    }
    const nodes = new Set<number>()
    const roots = new Set<number>()
    const climb = (number: number): void => {
      if (nodes.has(number)) return
      nodes.add(number)
      const parent = numberIn(at(number)?.fields?.get('/Parent'))
      if (parent === undefined) roots.add(number)
      else climb(parent)
    }
    const keptMark = (item: string): boolean => {
      const number = numberIn(item)
      const mark = number === undefined ? undefined : at(number)?.fields
      const own = mark?.get(ownName)
      if (own !== undefined) revise(number, { [ownName]: wordsAsText(relabelled(wordsIn(own))) })
      if (mark?.get('/Subtype') === '/Widget' && number !== undefined) climb(number)
      if (mark?.get('/Subtype') !== '/Link' || keptLink(number, mark)) return true
      this.#omitted++
      return false
    }
    const catalog = fieldsOf(/\/Root (\d+ \d+ R)/.exec(trailer)?.[1])
    for (const [old, number] of chosen) {
      const page = new Map(at(old)?.fields)
      for (let above = page; above.has('/Parent'); above = new Map(fieldsOf(above.get('/Parent'))))
        for (const key of inherited) {
          const value = above.get(key)
          if (value !== undefined && !page.has(key)) page.set(key, value)
        }
      for (const key of ['/Parent', '/B', '/StructParents']) page.delete(key)
      const marks = itemsOf(page.get('/Annots')).filter(keptMark)
      if (marks.length === 0) page.delete('/Annots')
      else page.set('/Annots', listOf(marks))
      this.#pages.push(number)
      this.#write(number, withReferences(textOf(page), swap).replace(/^<</, '<</Parent 2 0 R '))
    }
    for (const node of nodes) {
      const kids = itemsOf(at(node)?.fields?.get('/Kids')).filter((kid) => nodes.has(numberIn(kid) ?? 0))
      if (kids.length > 0) revise(node, { '/Kids': listOf(kids) })
    }
    for (const root of roots) {
      const name = this.#nameLike(wordsIn(at(root)?.fields?.get('/T') ?? '()'))
      if (name !== undefined) revise(root, { '/T': wordsAsText(name) })
      this.#fields.push(swap(root) ?? 0)
    }
    if (roots.size > 0)
      for (const [name, font] of fieldsOf(fieldsOf(fieldsOf(catalog.get('/AcroForm')).get('/DR')).get('/Font')))
        if (!this.#fonts.has(name)) this.#fonts.set(name, withReferences(font, swap))
    const layers = fieldsOf(catalog.get('/OCProperties'))
    const shown = fieldsOf(layers.get('/D'))
    this.#gather('/OCGs', itemsOf(layers.get('/OCGs')), swap)
    for (const key of layerLists) this.#gather(key, itemsOf(shown.get(key)), swap)
    for (let number = waiting.pop(); number !== undefined; number = waiting.pop()) {
      const stored = at(number)
      if (stored === undefined) continue
      const text = withReferences(stored.fields === undefined ? stored.text : textOf(stored.fields), swap)
      this.#write(copies.get(number) ?? 0, text, stored.rest)
    }
  }

  finished(): ReadonlyMap<number, Uint8Array> {
    const kids = listOf(this.#pages.map((number) => `${number} 0 R`))
    const fields = listOf(this.#fields.map((number) => `${number} 0 R`))
    const form = `/AcroForm <</Fields ${fields} /DA (/Helv 0 Tf 0 g) /DR <</Font ${textOf(this.#fonts)}>>>>`
    const layers = new Map(layerLists.map((key) => [key, listOf(this.#layers.get(key) ?? [])]))
    const groups = this.#layers.get('/OCGs') ?? []
    const optional = `/OCProperties <</OCGs ${listOf(groups)} /D ${textOf(layers)}>>`
    this.#write(
      1,
      `<</Type /Catalog /Pages 2 0 R ${this.#fields.length > 0 ? form : ''} ${groups.length > 0 ? optional : ''}>>`,
    )
    this.#write(2, `<</Type /Pages /Count ${this.#pages.length} /Kids ${kids}>>`)
    return this.#bodies
  }

  #reserve(): number {
    return this.#next++
  }

  #relabelling(): (own: string) => string {
    const source = this.#sources++
    const shift = this.#lastMark
    return (own) =>
      own.replaceAll(/"(id|annotation)":"([akv])_(\w+)"/gu, (_, key: string, kind: string, name: string) => {
        if (kind === 'v') return `"${key}":"v_${name}${source === 0 ? '' : `s${source}`}"`
        const number = Number(name) + shift
        this.#lastMark = Math.max(this.#lastMark, number)
        return `"${key}":"${kind}_${number}"`
      })
  }

  #nameLike(name: string): string | undefined {
    let next = name
    for (let copy = 2; this.#names.has(next); copy++) next = `${name}_${copy}`
    this.#names.add(next)
    return next === name ? undefined : next
  }

  #gather(key: string, items: readonly string[], swap: (number: number) => number | undefined): void {
    this.#layers.set(key, [...(this.#layers.get(key) ?? []), ...items.map((item) => withReferences(item, swap))])
  }

  #write(number: number, text: string, rest: Uint8Array = bytesOf('\r\nendobj\r\n')): void {
    const head = bytesOf(`${number} 0 obj\r\n${text}`)
    const end = rest.length === 0 ? bytesOf('\r\nendobj\r\n') : rest
    const body = new Uint8Array(head.length + end.length)
    body.set(head)
    body.set(end, head.length)
    this.#bodies.set(number, body)
  }
}
