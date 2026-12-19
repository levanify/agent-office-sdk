const beat = 1_000 / 60
const beats = (ms: number): number => Math.round(ms / beat)

export function missedFrames(gaps: readonly number[]): number {
  const each = gaps.reduce((sum, ms) => sum + Math.max(0, beats(ms) - 1), 0), whole = beats(gaps.reduce((sum, ms) => sum + ms, 0)) - gaps.length
  return Math.max(each, whole)
}
export interface Scrolled { readonly made: number; readonly shown: number; readonly missed: number; readonly allowed: number; readonly calm: boolean; readonly startedLate?: boolean }
export function afterTheStart(gaps: readonly number[], startWithin: number | undefined): { readonly startedLate: boolean; readonly gaps: readonly number[] } {
  return startWithin === undefined ? { startedLate: false, gaps } : { startedLate: (gaps[0] ?? 0) > startWithin, gaps: gaps.slice(1) }
}
export function verdictOn({ made, shown, missed, allowed, calm, startedLate = false }: Scrolled): 'good' | 'bad' | 'not decided' {
  if (missed > allowed || startedLate) return calm ? 'bad' : 'not decided'
  return shown + missed < made - 1 ? 'not decided' : 'good'
}
