import { changeFor, doc } from '@office/doc'
import { seededNumbers } from '@office/draw'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { RandomEdits } from './random-edits.ts'
import { runEdits } from './run-edits.ts'
import { leftUnsaid } from './said-and-done.ts'
import { contextFrom } from './sample-document.ts'
import { notTrueAnyMore } from './still-true.ts'

export interface ChainRan { readonly steps: number; readonly refused: readonly string[]; readonly wrong: string | undefined; readonly last: Uint8Array }
const computerWords = /Zod|expected|"code"|undefined|\bnull\b|NaN/
export function runChain(seed: number, length: number, start: Uint8Array, seen: (file: Uint8Array, edit: string) => void = () => undefined): ChainRan {
  const random = new RandomEdits(seededNumbers(seed)), context = contextFrom(`c${seed}x`), refused: string[] = [], said: string[] = []
  let last = start, steps = 0
  for (let i = 0; i < length; i++) {
    const step = random.step(doc.open(last)), wrong = (why: string): ChainRan => ({ steps, refused, last, wrong: `${why}\n${said.slice(-4).join('\n')}` })
    said.push(JSON.stringify(step))
    const ran = runEdits(last, [step], context)
    if ('refused' in ran) {
      refused.push(`${step.edit}: ${ran.refused}`)
      if (ran.refused.length < 8 || ran.refused.startsWith('A refused edit') || computerWords.test(ran.refused)) return wrong(ran.refused)
      continue
    }
    if (ran.wrong !== undefined) return wrong(ran.wrong)
    const faults = checkPackage(OfficePackage.open(ran.file))
    if (faults.length > 0) return wrong(`The file has faults: ${JSON.stringify(faults.slice(0, 3))}`)
    const silent = leftUnsaid(doc.open(last), doc.open(ran.after), ran.recorded)
    if (silent.length > 0) return wrong(`The change does not name every place: ${silent.slice(0, 5).join(', ')}`)
    const told = changeFor(ran.recorded, 'viewer', doc.open(ran.after)), untrue = notTrueAnyMore(doc.open(last), doc.open(ran.after), step, JSON.stringify(told))
    if (untrue !== undefined) return wrong(untrue)
    steps++
    last = ran.after
    seen(ran.file, step.edit)
  }
  return { steps, refused, last, wrong: undefined }
}
