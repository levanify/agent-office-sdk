import type { Entry } from '../mistakes/entry.ts'
import { askPerson, note, refuse, type Finding } from './findings.ts'
import { fileOf, nameOf, type Result, type Results } from './test-results.ts'

const flat = (text: string): string => text.replaceAll(/\s+/g, ' ').trim()
export function whyNoProof(result: Result | undefined, failedWith: string, reportSaysCrash: boolean): string | undefined {
  if (result === undefined) return 'the runner did not find it. A file that is missing, or that cannot be read, proves nothing'
  if (result.state === 'passed') return 'it passes there already, so it does not show the fault'
  if (result.state === 'could not run') return `it could not run there, and that proves nothing: ${flat(result.says).slice(0, 300)}`
  const [first = ''] = result.says.split('\n')
  if (!first.startsWith('AssertionError: ')) return `it stopped before it compared anything, and a crash proves nothing: ${flat(first).slice(0, 300)}`
  if (/to not throw|not to throw|but got .*Error/i.test(first) && !reportSaysCrash) return 'it only shows that something throws, and the report does not speak of a crash. Compare what came out with what should have'
  if (!flat(result.says).includes(flat(failedWith))) return `it fails for another reason than the one that was given. It says: ${flat(first).slice(0, 300)}`
  return undefined
}
interface Runs { readonly entry: Entry; readonly reportSaysCrash: boolean; readonly known: ReadonlySet<string>; readonly base: Results; readonly changed: Results }
export function judgeProof({ entry, reportSaysCrash, known, base, changed }: Runs): readonly Finding[] {
  const name = nameOf(entry.case.file, entry.case.name), without = base.get(name) ?? base.get(fileOf(name)), no = whyNoProof(without, entry.case.failedWith, reportSaysCrash), now = changed.get(name), added = [...changed.keys()].filter((n) => !known.has(n)), idle = added.filter((n) => base.get(n)?.state === 'passed')
  return [
    ...(added.includes(name) ? [] : [refuse(`"${name}" is not a new case in this change`)]),
    ...(no === undefined ? [note(`"${name}" fails without the fix: ${flat(without?.says.split('\n')[0] ?? '').slice(0, 300)}`)] : [refuse(`"${name}" is no proof on the base: ${no}`)]),
    ...(now?.state === 'passed' ? [] : [refuse(`"${name}" does not pass with the fix: ${flat(now?.says ?? 'it was not found').slice(0, 300)}`)]),
    ...added.filter((n) => n !== name && changed.get(n)?.state !== 'passed').map((n) => refuse(`The new case "${n}" does not pass`)),
    ...(idle.length === 0 ? [] : [askPerson(`${idle.length} new cases pass without the fix too, so they show nothing new: ${idle.slice(0, 5).join(', ')}`)]),
  ]
}
