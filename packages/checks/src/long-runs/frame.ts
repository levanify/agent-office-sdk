import { seededNumbers } from '@office/draw'
import { Turns } from './turns.ts'

export interface Chain { readonly seed: number; readonly length: number }
export interface Ran { readonly wrong: string | undefined; readonly counts?: Readonly<Record<string, number>> }
export interface Opened { readonly play: (turns: Turns, chain: Chain) => Ran | Promise<Ran>; readonly close?: () => Promise<void> }
export interface LongRun { readonly proves: string; readonly says: string; readonly length: number; readonly seconds?: number; readonly numbers?: (seed: number) => () => number; readonly opens: () => Opened | Promise<Opened> }
export interface Played extends Ran { readonly steps: readonly number[] }
export interface Shorter { readonly steps: readonly number[]; readonly wrong: string; readonly said: readonly string[]; readonly tries: number }

const report = (error: unknown): string => (error instanceof Error ? error.stack ?? error.message : String(error))
async function tried({ play }: Opened, turns: Turns, chain: Chain): Promise<Ran> { try { return await play(turns, chain) } catch (error) { return { wrong: report(error) } } }
const sourceOf = ({ numbers = seededNumbers }: LongRun, { seed }: Chain): (() => number) => numbers(seed)

export async function playChain(run: LongRun, opened: Opened, chain: Chain, only?: readonly number[]): Promise<Played> {
  const turns = new Turns(chain.seed, sourceOf(run, chain)), ran = await tried(opened, turns, chain)
  if (only === undefined) return { ...ran, steps: turns.taken }
  const again = new Turns(chain.seed, sourceOf(run, chain), { drawn: turns.drawn, only })
  return { ...await tried(opened, again, chain), steps: again.taken }
}

export const kindOf = (wrong: string): string => (wrong.split('\n')[0] ?? '').replaceAll(/"[^"]*"|'[^']*'|[\d.,:]+/g, '').slice(0, 60)
export async function fewest(all: readonly number[], stillFails: (kept: readonly number[]) => Promise<boolean>): Promise<readonly number[]> {
  let kept = all
  for (let size = Math.ceil(all.length / 2); size >= 1;) {
    let cut = false
    for (let at = 0; at < kept.length;) {
      const without = [...kept.slice(0, at), ...kept.slice(at + size)]
      if (await stillFails(without)) { kept = without; cut = true } else at += size
    }
    if (size === 1 && !cut) break
    size = Math.max(1, Math.floor(size / 2))
  }
  return kept
}
export async function makeShorter(run: LongRun, opened: Opened, chain: Chain, until = Number.POSITIVE_INFINITY): Promise<Shorter | undefined> {
  const turns = new Turns(chain.seed, sourceOf(run, chain)), first = await tried(opened, turns, chain)
  if (first.wrong === undefined) return undefined
  const kind = kindOf(first.wrong), found = { wrong: first.wrong, said: turns.said, tries: 1 }
  const steps = await fewest(turns.taken, async (only) => {
    if (Date.now() > until) return false
    found.tries++
    const again = new Turns(chain.seed, sourceOf(run, chain), { drawn: turns.drawn, only }), { wrong } = await tried(opened, again, chain), same = wrong !== undefined && kindOf(wrong) === kind
    if (same) Object.assign(found, { wrong, said: again.said })
    return same
  })
  return { steps, ...found }
}
