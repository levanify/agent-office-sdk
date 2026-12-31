import { Schema } from 'effect'
import { taking, calendarDate } from '@office/core'
import type { Ran } from './standing.ts'

const words = Schema.Trim.check(Schema.isMinLength(1))
const ids = Schema.Array(words).check(Schema.isMinLength(1))
const cases = Schema.Array(taking({ file: words, title: words })).check(Schema.isMinLength(1))
const beta = taking({
  decided: calendarDate,
  basic: Schema.Array(taking({ ids, works: Schema.optional(cases), keepsData: Schema.optional(cases) })),
  office: Schema.Array(taking({ why: words, ids })),
  speed: Schema.Array(taking({ why: words, ids, cases })),
  exempt: Schema.Array(taking({ proof: Schema.String, why: Schema.String, ids })),
  notAsked: Schema.Array(taking({ proof: words, why: words })),
})
export type Beta = typeof beta.Type
export const readBeta = (text: string): Beta => Schema.decodeUnknownSync(beta)(JSON.parse(text))

type Proof = 'works' | 'keeps data' | 'office' | 'speed'
type Case = Pick<Ran, 'file' | 'title'>
export interface BetaClaim {
  readonly id: string
  readonly tests: readonly (Case & { readonly covers: readonly string[] })[]
}
export interface BetaEvidence {
  readonly features: readonly string[]
  readonly claims: readonly BetaClaim[]
  readonly ran: readonly Ran[] | undefined
  readonly speed: readonly Ran[] | undefined
  readonly office: ReadonlySet<string>
}
interface Decided {
  readonly id: string
  readonly proof: Proof
}
interface Explained extends Decided {
  readonly why: string
}
const extra = ['office', 'speed'] as const
const safe: ReadonlySet<string> = new Set(['persist', 'export', 'undo', 'import'])

function decisionErrors(decision: Beta, features: ReadonlySet<string>): readonly string[] {
  const errors: string[] = []
  const spared = new Map<string, number>()
  const known = (id: string): void => {
    if (!features.has(id)) errors.push(`${id} is not a feature of the beta`)
  }
  for (const { proof, why, ids: named } of decision.exempt) {
    if (why.trim() === '') errors.push(`${named.join(', ')} exempt from ${proof} without a reason`)
    if (proof === 'works' || proof === 'keeps data') errors.push(`${named.join(', ')}: the basic test cannot be exempt`)
    else if (!extra.some((one) => one === proof)) errors.push(`${proof} is an unknown proof`)
    for (const id of named) {
      known(id)
      spared.set(proof + id, (spared.get(proof + id) ?? 0) + 1)
    }
  }
  for (const { ids: named } of decision.basic) named.forEach(known)
  for (const proof of extra) {
    const required = decision[proof].flatMap((one) => one.ids)
    required.forEach(known)
    for (const id of features) {
      const asks = required.filter((one) => one === id).length,
        frees = spared.get(proof + id) ?? 0
      if (asks > 0 && frees > 0) errors.push(`${id} is both required and exempt for ${proof}`)
      else if (asks + frees > 1) errors.push(`${id} is decided twice for ${proof}`)
      else if (asks + frees === 0) errors.push(`${id} has no decision about ${proof}`)
    }
  }
  return errors
}

function problemOf(wanted: readonly Case[], ran: readonly Ran[] | undefined): string | undefined {
  if (wanted.length === 0) return 'No test is named for it'
  if (ran === undefined) return 'Nobody has run the tests on this commit'
  for (const { file, title } of wanted) {
    const its = ran.filter((one) => one.file === file && one.title === title)
    if (its.length !== 1) return `${its.length === 0 ? 'Did not run' : 'Ran more than once'}: "${title}" in ${file}`
    if (its[0]?.state !== 'passed') return `Did not pass: "${title}" in ${file}`
  }
  return undefined
}

export function betaReport(decision: Beta, evidence: BetaEvidence) {
  const errors = decisionErrors(decision, new Set(evidence.features)),
    claims = new Map(evidence.claims.map((claim) => [claim.id, claim])),
    proven: Decided[] = [],
    exempt: Explained[] = [],
    missing: Explained[] = []
  const place = (id: string, proof: Proof, problem: string | undefined): void => {
    const spared = decision.exempt.find((one) => one.proof === proof && one.ids.includes(id))
    if (problem === undefined) proven.push({ id, proof })
    else if (spared !== undefined && proof !== 'works' && proof !== 'keeps data')
      exempt.push({ id, proof, why: spared.why })
    else missing.push({ id, proof, why: problem })
  }
  for (const id of evidence.features) {
    const tests = claims.get(id)?.tests ?? [],
      shared = decision.basic.filter((one) => one.ids.includes(id))
    const covering = (names: (cover: string) => boolean) => tests.filter(({ covers }) => covers.some(names))
    const works = [...covering((name) => name === 'behavior'), ...shared.flatMap((one) => one.works ?? [])],
      keeps = [...covering((name) => safe.has(name)), ...shared.flatMap((one) => one.keepsData ?? [])],
      timed = decision.speed.filter((one) => one.ids.includes(id)).flatMap((one) => one.cases)
    place(id, 'works', problemOf(works, evidence.ran))
    place(id, 'keeps data', problemOf(keeps, evidence.ran))
    place(id, 'office', evidence.office.has(id) ? undefined : 'No valid comparison with real Office is recorded')
    place(id, 'speed', problemOf(timed, evidence.speed))
  }
  const passes = evidence.ran?.every((one) => one.state === 'passed') === true
  return { errors, proven, exempt, missing, ready: passes && errors.length === 0 && missing.length === 0 }
}
