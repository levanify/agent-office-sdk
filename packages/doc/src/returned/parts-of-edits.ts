import { Result, Schema } from 'effect'
import { readAs, type StoredEdit } from '@office/core'
import type { DocReader } from '../model/doc.ts'
import { markOfTree, Steps } from '../model/steps.ts'
const readSteps = Schema.decodeUnknownSync(Steps)

export function halvesOf(_doc: DocReader, edit: StoredEdit): readonly StoredEdit[] | undefined {
  const { steps } = Result.getOrUndefined(readAs(Steps, edit.recorded)) ?? { steps: [] },
    half = steps.length >> 1
  if (half === 0 || !steps.every((s) => s.kind === 'instead') || new Set(steps.map((s) => s.of)).size < steps.length)
    return undefined
  return [steps.slice(0, half), steps.slice(half)].map((some) => ({
    ...edit,
    recorded: readSteps({ steps: some }),
  }))
}
export function overWhatIsThere(doc: DocReader, edit: StoredEdit): StoredEdit | undefined {
  const read = Result.getOrUndefined(readAs(Steps, edit.recorded))
  if (read === undefined) return undefined
  const steps = read.steps.map((s) => {
    const now = s.kind === 'instead' ? doc.find(s.of) : undefined
    return s.kind !== 'instead' || now === undefined ? s : { ...s, was: markOfTree(now) }
  })
  return { ...edit, recorded: readSteps({ ...read, steps }) }
}
