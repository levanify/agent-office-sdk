export interface Finding { readonly weight: 'refuse' | 'person' | 'note'; readonly says: string }
export const refuse = (says: string): Finding => ({ weight: 'refuse', says })
export const askPerson = (says: string): Finding => ({ weight: 'person', says })
export const note = (says: string): Finding => ({ weight: 'note', says })
export type Answer = 'accepted' | 'needs a person' | 'refused' | 'nothing changed' | 'good so far'
export interface Verdict { readonly answer: Answer; readonly findings: readonly Finding[] }
export const named = (names: readonly string[], most = 8): string => `${names.slice(0, most).map((name) => `\n     ${name}`).join('')}${names.length > most ? `\n     and ${names.length - most} more` : ''}`
export function answerFrom(findings: readonly Finding[], whole: boolean): Verdict {
  const has = (weight: Finding['weight']): boolean => findings.some((finding) => finding.weight === weight)
  return { findings, answer: has('refuse') ? 'refused' : has('person') ? 'needs a person' : whole ? 'accepted' : 'good so far' }
}
const signs = { refuse: 'NO    ', person: 'ASK   ', note: '      ' } as const
export const inWords = ({ answer, findings }: Verdict): string => `${findings.map(({ weight, says }) => `${signs[weight]}${says}`).join('\n')}\n\ngate: ${answer}\n`
