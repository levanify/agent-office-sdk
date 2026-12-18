import { shapes } from './shapes.data.ts'

export interface ChildRule { readonly name: string; readonly type: string | undefined; readonly rank: number; readonly optional: boolean; readonly many: boolean }
export interface Shape { readonly children: ReadonlyMap<string, readonly ChildRule[]>; readonly required: readonly ChildRule[]; readonly attributes: ReadonlySet<string>; readonly needed: readonly string[]; readonly open: boolean }

const marks = /^(\d+)([?*!+])([^=]+)(?:=(.+))?$/
export function shapeOf(type: string): Shape | undefined {
  const text = shapes.get(type)
  if (text === undefined) return undefined
  const own = type.slice(0, type.indexOf(':')), open = text.startsWith('~'), [inside = '', about = ''] = (open ? text.slice(1) : text).split('|')
  const full = (name: string): string => (name.includes(':') ? name : `${own}:${name}`), children = new Map<string, readonly ChildRule[]>()
  for (const word of inside.split(' ')) {
    const m = marks.exec(word)
    if (m === null) continue
    const [, rank, mark = '', name = '', inner] = m, rule = { name: full(name), type: inner === undefined ? undefined : full(inner), rank: Number(rank), optional: mark === '?' || mark === '*', many: mark === '*' || mark === '+' }
    children.set(rule.name, [...(children.get(rule.name) ?? []), rule])
  }
  const attributes = about.split(' ').filter((a) => a !== '')
  return {
    children, open, required: [...children.values()].flat().filter((r) => !r.optional),
    attributes: new Set(attributes.map((a) => a.replace('!', ''))), needed: attributes.filter((a) => a.endsWith('!')).map((a) => a.slice(0, -1)),
  }
}
const shown = (name: string): string => (name.startsWith('s:') ? name.slice(2) : name)
export function orderOf(type: string): readonly string[] {
  const shape = shapeOf(type)
  if (shape === undefined) throw new Error(`The schemas know nothing called ${type}`)
  return [...shape.children.values()].flat().sort((a, b) => a.rank - b.rank).map((r) => shown(r.name))
}
