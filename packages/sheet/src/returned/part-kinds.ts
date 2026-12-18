import { formatRuleKind, inputRuleKind, linkKind, mergeKind, noteKind, sparklineKind, tableKind } from '../changing/list-kinds.ts'
import type { Swap } from '../changing/step.ts'
import type { ListKind } from '../changing/swaps.ts'
import type { SheetId } from '../model/ids.ts'
import type { Crossing } from './crossing.ts'

export interface Side<T> { readonly sheet: SheetId; readonly list: readonly T[]; readonly crossing: Crossing }
export interface Listed<T extends object> {
  readonly kind: ListKind<T>
  readonly called: string
  readonly own: ReadonlySet<string>
  readonly near: (item: T) => string
  readonly withId?: (item: T, id: string) => unknown
}
const firstArea = (areas: readonly { readonly fromRow: number; readonly fromColumn: number }[]): string => `${areas[0]?.fromRow ?? 0}/${areas[0]?.fromColumn ?? 0}`
const none: ReadonlySet<string> = new Set(), ids: ReadonlySet<string> = new Set(['id']), withOwn = (...names: readonly string[]): ReadonlySet<string> => new Set(['id', ...names])
const listed = <T extends object>(its: Listed<T>): Readonly<Listed<T>> => its
export const merges = listed({ kind: mergeKind, called: 'merged cells', own: none, near: mergeKind.key })
export const links = listed({ kind: linkKind, called: 'web links', own: none, near: linkKind.key })
export const inputRules = listed({ kind: inputRuleKind, called: 'rules for input', own: ids, near: (r) => `${r.kind} ${firstArea(r.areas)}`, withId: (r, id) => ({ ...r, id: `e_${id}` }) })
export const formatRules = listed({ kind: formatRuleKind, called: 'rules for colours', own: withOwn('priority'), near: (r) => `${r.kind} ${firstArea(r.areas)}`, withId: (r, id) => ({ ...r, id: `e_${id}` }) })
export const tables = listed({ kind: tableKind, called: 'tables', own: withOwn('part'), near: (t) => t.name.toLowerCase(), withId: (t, id) => ({ ...t, id: `b_${id}`, part: undefined }) })
export const notes = listed({ kind: noteKind, called: 'notes', own: withOwn('ours', 'from'), near: noteKind.key })
export const sparklines = listed({ kind: sparklineKind, called: 'small charts in cells', own: none, near: sparklineKind.key })

function paired<T>(old: readonly T[], now: readonly T[], keys: readonly ((item: T, isOld: boolean) => string)[]): ReadonlyMap<T, T> {
  const oldOf = new Map<T, T>(), used = new Set<T>()
  for (const key of keys) {
    const waiting = Map.groupBy(old.filter((o) => !used.has(o)), (o) => key(o, true))
    for (const n of now) { const was = oldOf.has(n) ? undefined : waiting.get(key(n, false))?.shift(); if (was !== undefined) { oldOf.set(n, was); used.add(was) } }
  }
  return oldOf
}
export interface Three<T> { readonly mine: readonly T[]; readonly gave: Side<T>; readonly came: Side<T> }
export interface Swapped<T> { readonly swaps: readonly Swap<T>[]; readonly now: readonly T[] }
export function swapsFor<T extends object>({ mine, gave, came }: Three<T>, { kind, own, near, withId }: Listed<T>, nextId: () => string): Swapped<T> {
  const said = (item: T, { crossing, sheet }: Side<T>): string => JSON.stringify(crossing.canonical(sheet, without(item, own))), over = (item: T, { crossing, sheet }: Side<T>): T => kind.read(crossing.value(sheet, item))
  const gaveAs = new Map(gave.list.map((g) => [g, over(g, gave)])), cameAs = new Map(came.list.map((c) => [c, over(c, came)])), near_ = (as: ReadonlyMap<T, T>) => (item: T): string => near(as.get(item) ?? item)
  const gaveOf = paired(gave.list, came.list, [(i, isOld) => said(i, isOld ? gave : came), (i, isOld) => near_(isOld ? gaveAs : cameAs)(i)])
  const plain = (i: T): string => JSON.stringify(without(i, own)), mineOf = paired(mine, gave.list, [(i, isOld) => plain(isOld ? i : gaveAs.get(i) ?? i), (i, isOld) => near(isOld ? i : gaveAs.get(i) ?? i)]), stays = new Set(gaveOf.values()), swaps: Swap<T>[] = [], now: T[] = []
  for (const g of gave.list) { const here = mineOf.get(g); if (!stays.has(g) && here !== undefined) swaps.push({ from: here }) }
  for (const c of came.list) {
    const was = gaveOf.get(c), here = was === undefined ? undefined : mineOf.get(was), from = was === undefined ? undefined : gaveAs.get(was), to = cameAs.get(c)
    if (to === undefined || was !== undefined && said(c, came) === said(was, gave)) { if (here !== undefined) now.push(here); continue }
    if (from === undefined || here === undefined) { const fresh = withId === undefined ? to : kind.read(withId(to, nextId())); swaps.push({ to: fresh }); now.push(fresh); continue }
    now.push(kind.read(keeping(to, here, own)))
    if (kind.key(here) === kind.key(kind.read(keeping(to, here, own)))) swaps.push({ from: kind.read(keeping(from, here, own)), to: kind.read(keeping(to, here, own)) })
    else swaps.push({ from: here }, { to: kind.read(keeping(to, here, own)) })
  }
  return { swaps, now }
}
const without = (item: object, own: ReadonlySet<string>): Readonly<Record<string, unknown>> => Object.fromEntries(Object.entries(item).filter(([name, value]: [string, unknown]) => !own.has(name) && value !== undefined))
function keeping(item: object, here: object, own: ReadonlySet<string>): Readonly<Record<string, unknown>> {
  const held = Object.fromEntries(Object.entries(here).filter(([name]) => own.has(name)))
  return { ...without(item, own), ...held }
}
