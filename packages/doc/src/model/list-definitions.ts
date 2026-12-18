import { element, withChildren, type Element } from '@office/ooxml'
import { hashOf } from './ids.ts'
import { colourAttributes, type BulletInput } from './style-input.ts'
import type { Theme } from './theme.ts'
import { drop, put, setting, twips, valueOf } from './tree.ts'

export type ListKind = Exclude<BulletInput, 'none'>
const step = 18, deep = [0, 1, 2, 3, 4, 5, 6, 7, 8] as const
const formats: ReadonlyMap<string, readonly [string, string]> = new Map<string, readonly [string, string]>([['1.', ['decimal', '.']], ['1)', ['decimal', ')']], ['a.', ['lowerLetter', '.']], ['A.', ['upperLetter', '.']], ['a)', ['lowerLetter', ')']], ['i.', ['lowerRoman', '.']], ['I.', ['upperRoman', '.']], ['1.1.1', ['decimal', '.']]])
const cycle = ['decimal', 'lowerLetter', 'lowerRoman'] as const
const signs: readonly (readonly [string, string])[] = [['\uF0B7', 'Symbol'], ['o', 'Courier New'], ['\uF0A7', 'Wingdings']]

function levelOf(kind: ListKind, depth: number, theme: Theme): Element {
  const colour = typeof kind === 'string' || kind.colour === undefined ? undefined : element('w:color', colourAttributes(theme, kind.colour, 'text')), left = twips(step * (depth + 1)), indent = (hanging: number): Element => element('w:pPr', {}, [element('w:ind', { 'w:left': left, 'w:hanging': hanging })])
  if (typeof kind === 'string' || 'sign' in kind) {
    const [sign, font] = typeof kind === 'string' ? signs[depth % signs.length] ?? ['\uF0B7', 'Symbol'] : [kind.sign, kind.font ?? 'Arial']
    return element('w:lvl', { 'w:ilvl': depth }, [setting('w:start', 1), setting('w:numFmt', 'bullet'), setting('w:lvlText', sign), setting('w:lvlJc', 'left'), indent(twips(step)), element('w:rPr', {}, [element('w:rFonts', { 'w:ascii': font, 'w:hAnsi': font, 'w:cs': font, 'w:hint': 'default' }), colour])])
  }
  const [first, ending] = formats.get(kind.numbers) ?? ['decimal', '.'], legal = kind.numbers === '1.1.1', own = cycle.findIndex((f) => f === first)
  const format = depth === 0 || legal ? first : own < 0 ? cycle[depth % cycle.length] ?? 'decimal' : cycle[(own + depth) % cycle.length] ?? 'decimal'
  const text = legal ? deep.slice(0, depth + 1).map((d) => `%${d + 1}`).join('.') + (depth === 0 ? '.' : '') : `%${depth + 1}${ending}`
  return element('w:lvl', { 'w:ilvl': depth }, [setting('w:start', depth === 0 ? kind.from ?? 1 : 1), setting('w:numFmt', format), setting('w:lvlText', text), setting('w:lvlJc', 'left'), element('w:pPr', {}, [element('w:ind', legal ? { 'w:left': twips(step + 9 * depth * 1.5), 'w:hanging': twips(step + 9 * depth * 1.5) } : { 'w:left': left, 'w:hanging': twips(step) })]), ...(colour === undefined ? [] : [element('w:rPr', {}, [colour])])])
}
export function listDefinition(kind: ListKind, id: string, theme: Theme): Element {
  const mark = (salt: string): string => hashOf(`${salt}${id}`).toString(16).toUpperCase().padStart(8, '0')
  return element('w:abstractNum', { 'w:abstractNumId': id }, [setting('w:nsid', mark('list')), setting('w:multiLevelType', 'hybridMultilevel'), setting('w:tmpl', mark('look')), ...deep.map((depth) => levelOf(kind, depth, theme))])
}
export const listUse = (id: string, definition: string, starts: ReadonlyMap<number, number> = new Map()): Element =>
  element('w:num', { 'w:numId': id }, [setting('w:abstractNumId', definition), ...[...starts].map(([depth, from]) => element('w:lvlOverride', { 'w:ilvl': depth }, [setting('w:startOverride', from)]))])
export const linkedLevel = (definition: Element, level: number, style: string): Element => withChildren(definition, definition.children.map((c) => {
  if (typeof c === 'string' || c.name !== 'w:lvl') return c
  return c.attributes['w:ilvl'] === String(level) ? put(c, setting('w:pStyle', style)) : valueOf(c, 'w:pStyle') === style ? drop(c, 'w:pStyle') : c
}))
