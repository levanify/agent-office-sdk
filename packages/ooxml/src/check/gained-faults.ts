import type { Fault } from './fault.ts'

export interface Gained { readonly fresh: readonly Fault[]; readonly spread: readonly Fault[] }
const count = /^(\d+) (?=cells )|\. (\d+) times$/
const rule = (f: Fault): string => `${f.kind}|${f.place}|${f.message.replace(count, '')}`
const times = (f: Fault): number => { const said = count.exec(f.message); return Number(said?.[1] ?? said?.[2] ?? 1) }

export function gainedFaults(now: readonly Fault[], before: readonly Fault[]): Gained {
  const had = new Map<string, number>(), rules = new Set(before.map(rule)), fresh: Fault[] = [], spread: Fault[] = []
  for (const f of before) had.set(`${f.part}|${rule(f)}`, (had.get(`${f.part}|${rule(f)}`) ?? 0) + times(f))
  for (const f of now) {
    const key = `${f.part}|${rule(f)}`, left = (had.get(key) ?? 0) - times(f)
    had.set(key, left)
    if (left < 0) (rules.has(rule(f)) ? spread : fresh).push(f)
  }
  return { fresh, spread }
}
