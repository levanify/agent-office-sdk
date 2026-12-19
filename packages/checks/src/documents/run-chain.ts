import { doc } from '@office/doc'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { turnsFrom, type Turns } from '../long-runs/turns.ts'
import { RandomEdits } from './random-edits.ts'
import { runEdits } from './run-edits.ts'
import { leftUnsaid } from './said-and-done.ts'
import { contextFrom } from './sample-document.ts'
import { notTrueAnyMore } from './still-true.ts'

export interface ChainRan { readonly steps: number; readonly refused: readonly string[]; readonly wrong: string | undefined; readonly last: Uint8Array }
const computerWords = /Zod|expected|"code"|undefined|\bnull\b|NaN/
export function runChain(from: Turns | number, length: number, start: Uint8Array, seen: (file: Uint8Array, edit: string) => void = () => undefined, known: ReadonlySet<string> = new Set()): ChainRan {
  const turns = turnsFrom(from), random = new RandomEdits(turns.next), context = contextFrom(`c${turns.seed}x`), refused: string[] = []
  let last = start, steps = 0
  for (const _ of turns.steps(length)) {
    const step = random.step(doc.open(last)), wrong = (why: string): ChainRan => ({ steps, refused, last, wrong: `${why}\n${turns.said.slice(-4).join('\n')}` })
    turns.say(JSON.stringify(step))
    const ran = runEdits(last, [step], context, known)
    if ('refused' in ran) {
      refused.push(`${step.edit}: ${ran.refused}`)
      if (ran.refused.length < 8 || ran.refused.startsWith('A refused edit') || computerWords.test(ran.refused)) return wrong(ran.refused)
      continue
    }
    if (ran.wrong !== undefined) return wrong(ran.wrong)
    const faults = checkPackage(OfficePackage.open(ran.file)).map((f) => JSON.stringify(f)).filter((f) => !known.has(f))
    if (faults.length > 0) return wrong(`The file has faults: ${faults.slice(0, 3).join(', ')}`)
    const silent = leftUnsaid(last, ran.recorded)
    if (silent.length > 0) return wrong(`The change does not name every place: ${silent.slice(0, 5).join(', ')}`)
    const untrue = notTrueAnyMore(doc.open(last), doc.open(ran.after), step, JSON.stringify(ran.told))
    if (untrue !== undefined) return wrong(untrue)
    steps++
    last = ran.after
    seen(ran.file, step.edit)
  }
  return { steps, refused, last, wrong: undefined }
}
