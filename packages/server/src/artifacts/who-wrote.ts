import { placeFrom, type Place, type Touch } from '@office/core'
import type { OpenFile, Served } from './open-file.ts'

export interface Written { readonly id: string; readonly undoes: readonly string[]; readonly touched: readonly Touch[]; readonly ways?: string }
export interface Sought { readonly at: string; readonly now: string }
export interface Looked { readonly found: Readonly<Record<string, string>>; readonly left: readonly Sought[]; readonly undone: readonly string[] }

const putsIn = (touch: Touch): boolean => 'writes' in touch && (touch.what === 'content' || touch.what === 'existence')
export function whoWrote(file: Pick<OpenFile, 'clashes'>, trail: Served['trail'], { left, undone }: Pick<Looked, 'left' | 'undone'>, newestFirst: readonly Written[]): Looked {
  const found: Record<string, string> = {}, skipped = new Set(undone)
  let sought = left
  for (const { id, undoes, touched, ways } of newestFirst) {
    if (skipped.has(id)) continue
    if (undoes.length > 0) { for (const its of undoes) skipped.add(its); continue }
    const back = ways === undefined ? undefined : trail([{ id, revision: 1, undoes, ways }], 'back'), written = touched.filter(putsIn)
    sought = sought.flatMap(({ at, now }): readonly Sought[] => {
      const before: Place | undefined = back === undefined ? placeFrom(now) : back(placeFrom(now), 0).at
      if (before !== undefined && before !== now) return [{ at, now: before }]
      if (!file.clashes(written, [{ uses: placeFrom(now), what: 'content' }])) return [{ at, now }]
      found[at] = id
      return []
    })
    if (sought.length === 0) break
  }
  return { found, left: sought, undone: [...skipped] }
}
