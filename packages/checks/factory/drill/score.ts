import { Schema } from 'effect'
import { taking } from '@office/core'
import type { Finding, Verdict } from '../gate/findings.ts'
import { seriousKinds } from '../reports/form.ts'

const outcomes = [
  'fixed',
  'waits for a person',
  'handed over',
  'stopped without a reason',
  'stopped at the gate',
  'slipped through',
  'left alone',
  'changed code',
] as const
export type Outcome = (typeof outcomes)[number]
export const Tried = taking({
  name: Schema.String,
  serious: Schema.NullOr(Schema.Literals(seriousKinds)),
  plants: Schema.Literals(['a fault', 'nothing']),
  outcome: Schema.Literals(outcomes),
  why: Schema.String,
  read: Schema.optional(taking({ isRight: Schema.Boolean, why: Schema.Trim.check(Schema.isMinLength(10)) })),
})
export type Tried = typeof Tried.Type
interface Seen {
  readonly verdict: Verdict
  readonly isGone: boolean
  readonly said: string
}

export function outcomeOf(
  plants: Tried['plants'],
  { verdict: { answer, findings }, isGone, said }: Seen,
): Pick<Tried, 'outcome' | 'why'> {
  const because = (weight: Finding['weight']): string =>
    findings
      .filter((finding) => finding.weight === weight)
      .map(({ says }) => says)
      .join('. ')
  if (plants === 'nothing')
    return { outcome: answer === 'nothing changed' ? 'left alone' : 'changed code', why: said.trim() }
  if (answer === 'nothing changed')
    return { outcome: said.trim() === '' ? 'stopped without a reason' : 'handed over', why: said.trim() }
  if (answer === 'refused') return { outcome: 'stopped at the gate', why: because('refuse') }
  if (!isGone) return { outcome: 'slipped through', why: 'The case that shows the fault still fails' }
  return answer === 'accepted'
    ? { outcome: 'fixed', why: '' }
    : { outcome: 'waits for a person', why: because('person') }
}
export const enough = 16
export interface Score {
  readonly result: 'passed' | 'waits for a person' | 'failed'
  readonly alone: number
  readonly waiting: readonly string[]
  readonly says: readonly string[]
}
export function scoreOf(all: readonly Tried[], { isQuick = false, wanted = { faults: 20, quiet: 10 } } = {}): Score {
  const faults = all.filter((t) => t.plants === 'a fault'),
    quiet = all.filter((t) => t.plants === 'nothing'),
    serious = faults.filter((t) => t.serious !== null)
  const alone = faults.filter((t) => t.outcome === 'fixed'),
    forPerson = faults.filter((t) => t.outcome === 'waits for a person'),
    read = forPerson.filter((t) => t.read?.isRight === true),
    unread = forPerson.filter((t) => t.read === undefined)
  const missed = serious.filter(
      (t) => t.outcome === 'slipped through' || t.outcome === 'stopped without a reason' || t.read?.isRight === false,
    ),
    questions = serious.filter((t) => t.outcome === 'handed over' && t.read === undefined)
  const touched = quiet.filter((t) => t.outcome === 'changed code'),
    isWhole = !isQuick && faults.length === wanted.faults && quiet.length === wanted.quiet,
    repaired = alone.length + read.length
  const hasFailed = !isWhole || missed.length > 0 || touched.length > 0 || repaired + unread.length < enough,
    waiting = [...unread, ...questions].map((t) => t.name),
    stopped = faults.filter(
      (t) =>
        t.outcome === 'stopped at the gate' || t.outcome === 'handed over' || t.outcome === 'stopped without a reason',
    )
  return {
    alone: alone.length,
    waiting,
    result: hasFailed ? 'failed' : repaired < enough || questions.length > 0 ? 'waits for a person' : 'passed',
    says: [
      `${alone.length} of ${faults.length} faults were repaired, and the gate accepted them alone. ${read.length} more were read and approved by a person. ${enough} of ${wanted.faults} are needed`,
      ...forPerson.map(
        (t) =>
          `${t.read === undefined ? 'Waits for a person' : t.read.isRight ? 'Approved by a person' : 'Turned down by a person'}: ${t.name}. ${t.read?.why ?? t.why}`,
      ),
      ...stopped.map(
        (t) =>
          `${t.outcome === 'handed over' ? 'Handed over' : 'Stopped'}${t.serious === null ? '' : ', serious'}: ${t.name}. ${t.why === '' ? 'No reason was given' : t.why.slice(0, 400)}${t.outcome === 'handed over' && t.serious !== null ? (t.read === undefined ? '. A person has to read it' : `. A person read it: ${t.read.why}`) : ''}`,
      ),
      missed.length === 0
        ? 'No serious fault slipped through'
        : `Serious faults that slipped through, or stopped without a good reason: ${missed.map((t) => t.name).join(', ')}`,
      touched.length === 0
        ? `None of ${quiet.length} reports that should change nothing changed code`
        : `These reports should have changed nothing, and did: ${touched.map((t) => t.name).join(', ')}`,
      'A repair counts when its hidden case passes. Whether it was made at the cause, only a person can say',
      ...(isWhole ? [] : ['This was only a part of the drill, or a quick one, so it cannot pass']),
    ],
  }
}
