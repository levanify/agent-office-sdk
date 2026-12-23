import { elementsOf, everyElement, textOf, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import { fieldName, fieldWords } from './inline.ts'
import { idOf, wholeOf } from './tree.ts'

export interface LongField {
  readonly name: string
  readonly code: string
  readonly paragraphs: readonly BlockId[]
  readonly ended: boolean
}
interface Open {
  readonly code: string
  readonly result: boolean
  readonly paragraphs: readonly BlockId[]
}

const mightHave = (p: Element): boolean =>
  elementsOf(p).some((c) => c.name !== 'w:pPr' && [...everyElement(c)].some((e) => e.name === 'w:fldChar'))
export function fieldsIn(paragraphs: Iterable<Element>): readonly LongField[] {
  const out: LongField[] = []
  let open: readonly Open[] = []
  for (const p of paragraphs) {
    const id = idOf(p)
    if (id === undefined) continue
    open = open.map((f) => ({ ...f, paragraphs: [...f.paragraphs, id] }))
    if (!mightHave(p)) continue
    for (const e of everyElement(p)) {
      const last = open.at(-1),
        kind = e.name === 'w:fldChar' ? e.attributes['w:fldCharType'] : undefined
      if (kind === 'begin') open = [...open, { code: '', result: false, paragraphs: [id] }]
      else if (last === undefined) continue
      else if (kind === 'separate') open = [...open.slice(0, -1), { ...last, result: true }]
      else if (kind === 'end') {
        open = open.slice(0, -1)
        out.push({ name: fieldName(last.code), code: last.code.trim(), paragraphs: last.paragraphs, ended: true })
      } else if (e.name === 'w:instrText' && !last.result)
        open = [...open.slice(0, -1), { ...last, code: last.code + textOf(e) }]
    }
  }
  return [
    ...out,
    ...open.map((f) => ({ name: fieldName(f.code), code: f.code.trim(), paragraphs: f.paragraphs, ended: false })),
  ]
}
export const longFields = (doc: DocReader): readonly LongField[] =>
  fieldsIn(doc.paragraphs).filter((f) => f.ended && f.paragraphs.length > 1)
export function cutField(doc: DocReader, gone: ReadonlySet<string>): LongField | undefined {
  return longFields(doc).find((f) => {
    const first = f.paragraphs[0] ?? '',
      last = f.paragraphs.at(-1) ?? ''
    return gone.has(first) !== gone.has(last)
  })
}

export function isContents(field: LongField): boolean {
  if (!field.ended || field.name !== 'TOC') return false
  const words = fieldWords(field.code)
    .slice(1)
    .map((word) => word.toLowerCase())
  const at = words.indexOf('\\c')
  if (at < 0) return true
  return (
    /^[\p{L}\p{N}_]+$/u.test(words[at + 1] ?? '') &&
    words.every((word, i) => i === at || i === at + 1 || word === '\\h' || word === '\\z')
  )
}
export interface ContentsChoice {
  readonly caption?: string
  readonly from: number
  readonly to: number
  readonly outline: boolean
  readonly links: boolean
  readonly styles: readonly (readonly [string, number])[]
}
export function readContentsCode(code: string): ContentsChoice {
  const words = fieldWords(code),
    after = (name: string): string | undefined => {
      const at = words.findIndex((w) => w.toLowerCase() === name)
      return at < 0 ? undefined : words[at + 1]
    }
  const caption = after('\\c')
  const range = /^(\d)\s*-\s*(\d)$/.exec(after('\\o') ?? ''),
    outline = words.some((w) => w.toLowerCase() === '\\u'),
    listed = (after('\\t') ?? '').split(/[,;]/).map((x) => x.trim())
  const styles = listed.flatMap((name, i): readonly (readonly [string, number])[] =>
    i % 2 === 0 && name !== '' ? [[name, wholeOf(listed[i + 1]) ?? 1]] : [],
  )
  const bare = words.some((w) => w.toLowerCase() === '\\o') && range === null,
    none = range === null && !bare && styles.length > 0
  return {
    ...(caption === undefined ? {} : { caption }),
    from: Number(range?.[1] ?? 1),
    to: Number(range?.[2] ?? (none ? 0 : 9)),
    outline,
    links: words.some((w) => w.toLowerCase() === '\\h'),
    styles,
  }
}
