import { child, elementsOf, textOf, type Element } from '@office/ooxml'
import { isOn } from './tree.ts'

export type PieceKind = 'text' | 'tab' | 'line' | 'page' | 'column' | 'object' | 'note' | 'mark'
export interface Field { readonly code: string; readonly simple: boolean; readonly start: Element }
export interface Around {
  readonly link: Element | undefined
  readonly control: Element | undefined
  readonly inserted: Element | undefined
  readonly deleted: Element | undefined
  readonly field: Field | undefined
}
export interface Piece extends Around {
  readonly kind: PieceKind
  readonly text: string
  readonly from: number
  readonly to: number
  readonly run: Element | undefined
  readonly node: Element
}
export interface Inline {
  readonly text: string
  readonly pieces: readonly Piece[]
}

export const objectCharacter = '\uFFFC'
const inserts: ReadonlySet<string> = new Set(['w:ins', 'w:moveTo'])
const deletes: ReadonlySet<string> = new Set(['w:del', 'w:moveFrom'])
export const wrappers: ReadonlySet<string> = new Set(['w:ins', 'w:moveTo', 'w:del', 'w:moveFrom', 'w:hyperlink', 'w:smartTag', 'w:customXml', 'w:sdt', 'w:sdtContent', 'w:fldSimple', 'w:dir', 'w:bdo'])
const counted: ReadonlyMap<string, readonly [PieceKind, string]> = new Map<string, readonly [PieceKind, string]>([
  ['w:tab', ['tab', '\t']], ['w:ptab', ['tab', '\t']], ['w:cr', ['line', '\v']], ['w:noBreakHyphen', ['text', '\u2011']], ['w:softHyphen', ['text', '\u00AD']], ['w:drawing', ['object', objectCharacter]], ['w:pict', ['object', objectCharacter]], ['w:object', ['object', objectCharacter]],
  ['mc:AlternateContent', ['object', objectCharacter]], ['w:footnoteReference', ['note', objectCharacter]], ['w:endnoteReference', ['note', objectCharacter]], ['w:footnoteRef', ['mark', '']], ['w:endnoteRef', ['mark', '']], ['w:separator', ['mark', '']], ['w:continuationSeparator', ['mark', '']],
  ['w:pgNum', ['mark', '']], ['w:ruby', ['text', '']],
])
export function contentOf(node: Element): readonly [PieceKind, string] | undefined {
  if (node.name === 'w:t') return ['text', textOf(node)]
  if (node.name === 'w:br') return node.attributes['w:type'] === 'page' ? ['page', '\f'] : node.attributes['w:type'] === 'column' ? ['column', '\u000E'] : ['line', '\v']
  if (node.name === 'w:sym') return ['text', symbolOf(node)]
  if (node.name === 'w:ruby') return ['text', elementsOf(child(node, 'w:rubyBase') ?? node).map((r) => elementsOf(r).map((t) => (t.name === 'w:t' ? textOf(t) : '')).join('')).join('')]
  return counted.get(node.name)
}
function symbolOf(node: Element): string {
  const code = Number.parseInt(node.attributes['w:char'] ?? '', 16)
  return Number.isInteger(code) && code > 0 && code < 0x10000 && (code < 0xd800 || code > 0xdfff) ? String.fromCharCode(code) : ''
}

interface OpenField { readonly start: Element; readonly code: string; readonly result: boolean; readonly from: number }
const nothing: Readonly<Around> = { link: undefined, control: undefined, inserted: undefined, deleted: undefined, field: undefined }

export function readInline(p: Element): Inline {
  const pieces: Piece[] = [], fields: OpenField[] = []
  let at = 0, text = ''
  const push = (kind: PieceKind, shown: string, run: Element | undefined, node: Element, around: Around): void => {
    const open = fields.at(-1), hidden = around.deleted !== undefined, length = hidden ? 0 : shown.length
    pieces.push({ ...around, field: open === undefined ? around.field : { code: open.code, simple: false, start: open.start }, kind, text: shown, from: at, to: at + length, run, node })
    at += length
    if (!hidden) text += shown
  }
  const inRun = (run: Element, around: Around): void => {
    for (const node of elementsOf(run)) {
      if (node.name === 'w:fldChar') {
        const kind = node.attributes['w:fldCharType'], open = fields.at(-1)
        if (kind === 'begin') fields.push({ start: node, code: '', result: false, from: pieces.length })
        else if (kind === 'separate' && open !== undefined) fields.splice(-1, 1, { ...open, result: true })
        else if (kind === 'end') { fields.pop(); if (open !== undefined && open.from === pieces.length && !fields.some((f) => !f.result)) pieces.push({ ...around, field: { code: open.code, simple: false, start: open.start }, kind: 'mark', text: '', from: at, to: at, run, node }) }
        continue
      }
      const open = fields.at(-1)
      if (open !== undefined && fields.some((f) => !f.result)) { if (node.name === 'w:instrText' && !open.result) fields.splice(-1, 1, { ...open, code: open.code + textOf(node) }); continue }
      if (node.name === 'w:delText') { push('text', textOf(node), run, node, around); continue }
      const content = contentOf(node)
      if (content !== undefined) push(content[0], content[1], run, node, around)
    }
  }
  const inside = (parent: Element, around: Around): void => {
    for (const c of elementsOf(parent)) {
      if (c.name === 'w:r') inRun(c, around)
      else if (c.name === 'm:oMath' || c.name === 'm:oMathPara') push('object', objectCharacter, undefined, c, around)
      else if (wrappers.has(c.name)) {
        const before = pieces.length, within = aroundWith(c, around)
        inside(c, within)
        if (c.name === 'w:fldSimple' && pieces.length === before) pieces.push({ ...within, kind: 'mark', text: '', from: at, to: at, run: undefined, node: c })
      }
    }
  }
  inside(p, nothing)
  return { text, pieces }
}
function aroundWith(c: Element, around: Around): Around {
  if (inserts.has(c.name)) return { ...around, inserted: c }
  if (deletes.has(c.name)) return { ...around, deleted: c }
  if (c.name === 'w:hyperlink') return { ...around, link: c }
  if (c.name === 'w:sdt') return { ...around, control: c }
  return c.name === 'w:fldSimple' ? { ...around, field: { code: c.attributes['w:instr'] ?? '', simple: true, start: c } } : around
}
export const fieldWords = (code: string): readonly string[] => [...code.matchAll(/"((?:[^"\\]|\\.)*)"|(\S+)/g)].map((m) => m[1] ?? m[2] ?? '')
export const pageAskedFor = ({ code, start }: Pick<Field, 'code' | 'start'>): string | undefined => (fieldName(code) !== 'PAGEREF' || isOn(start.attributes['w:fldLock'] ?? '0') || /\\p\b|\\#|\\\*\s*(?!MERGEFORMAT|CHARFORMAT)/i.test(code) ? undefined : fieldWords(code)[1])
export const fieldName = (code: string): string => (fieldWords(code)[0] ?? '').toUpperCase()
