import type { People } from '../connection/person-pages.ts'

export interface Whom { readonly id: string; readonly says: string; readonly words: readonly string[] }
type Called = { readonly is: 'one'; readonly to: string } | { readonly is: 'several' }
const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase()
export const personSays = ({ name, email }: { readonly name: string; readonly email?: string | undefined }): string => (email === undefined || email === '' ? name : `${name} (${email})`)
export function thoseToShareWith({ people, teams }: Pick<People, 'people' | 'teams'>): readonly Whom[] {
  const all = [...people.map((p): Whom => ({ id: p.id, says: personSays(p), words: p.email === undefined || p.email === '' ? [p.name] : [p.name, p.email] })), ...teams.map((t): Whom => ({ id: t.id, says: `${t.name} (team)`, words: [t.name] })), { id: 'everyone', says: 'Everyone in the organisation', words: [] }]
  return all.map((one) => all.some((other) => other !== one && same(other.says, one.says)) ? { ...one, says: `${one.says}, ${one.id}` } : one)
}
export function called(typed: string, all: readonly Whom[]): Called {
  const text = typed.trim(), chosen = all.find((one) => same(one.says, text) || one.id === text)
  if (chosen !== undefined) return { is: 'one', to: chosen.id }
  const [first, another] = all.filter((one) => one.words.some((word) => same(word, text)))
  return another === undefined ? { is: 'one', to: first?.id ?? text } : { is: 'several' }
}
