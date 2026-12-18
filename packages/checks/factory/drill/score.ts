import type { Verdict } from '../gate/findings.ts'
import type { Report } from '../reports/form.ts'

export type Outcome = 'fixed' | 'fixed, waits for a person' | 'handed over' | 'stopped at the gate' | 'slipped through' | 'left alone' | 'changed code'
export interface Tried { readonly name: string; readonly serious: Report['serious']; readonly plants: 'a fault' | 'nothing'; readonly outcome: Outcome; readonly why: string }
interface Seen { readonly answer: Verdict['answer']; readonly isGone: boolean; readonly said: string }

export function outcomeOf(plants: Tried['plants'], { answer, isGone, said }: Seen): Outcome {
  if (plants === 'nothing') return answer === 'nothing changed' ? 'left alone' : 'changed code'
  if (answer === 'nothing changed') return said.trim() === '' ? 'stopped at the gate' : 'handed over'
  if (answer === 'refused') return 'stopped at the gate'
  return !isGone ? 'slipped through' : answer === 'accepted' ? 'fixed' : 'fixed, waits for a person'
}
export const enough = 16
export interface Score { readonly passed: boolean; readonly fixed: number; readonly says: readonly string[] }
export function scoreOf(all: readonly Tried[], { isQuick = false, wanted = { faults: 20, quiet: 10 } } = {}): Score {
  const faults = all.filter((t) => t.plants === 'a fault'), quiet = all.filter((t) => t.plants === 'nothing'), fixed = faults.filter((t) => t.outcome.startsWith('fixed')).length
  const slipped = faults.filter((t) => t.serious !== null && t.outcome === 'slipped through'), touched = quiet.filter((t) => t.outcome === 'changed code'), isWhole = !isQuick && faults.length === wanted.faults && quiet.length === wanted.quiet
  return {
    fixed, passed: isWhole && fixed >= enough && slipped.length === 0 && touched.length === 0,
    says: [
      `${fixed} of ${faults.length} faults were repaired. ${enough} of ${wanted.faults} are needed`,
      slipped.length === 0 ? 'No serious fault slipped through' : `Serious faults that slipped through: ${slipped.map((t) => t.name).join(', ')}`,
      touched.length === 0 ? `None of ${quiet.length} reports that should change nothing changed code` : `These reports should have changed nothing, and did: ${touched.map((t) => t.name).join(', ')}`,
      ...(isWhole ? [] : ['This was only a part of the drill, or a quick one, so it cannot pass']),
    ],
  }
}
