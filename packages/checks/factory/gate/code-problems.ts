import type { Place } from '../closed/fresh-copy.ts'
import { runClosed } from '../closed/run-closed.ts'

export interface Problem {
  readonly file: string
  readonly says: string
}
const isProblem =
  /^\/?((?:packages|app|plugin)\/[\w./-]+\.(?:tsx?|md)|exceptions\.json)(?:\(\d+,\d+\)|:\d+(?::\d+)?)?:? ?(.*)$/
const read = (out: string): readonly Problem[] =>
  out.split('\n').flatMap((line) => {
    const [, file, says = ''] = isProblem.exec(line.trim()) ?? []
    return file === undefined ? [] : [{ file, says: says.replaceAll(/\d+/g, 'n') }]
  })

async function from(place: Place, name: string, script: string, args: readonly string[]): Promise<readonly Problem[]> {
  const { code, out, tookTooLong } = await runClosed(place, ['node', script, ...args], { minutes: 15 }),
    problems = read(out)
  return code !== 0 && problems.length === 0
    ? [{ file: name, says: tookTooLong ? 'took too long' : out.trim().slice(-800).replaceAll(/\d+/g, 'n') }]
    : problems
}
export const typeProblems = (place: Place): Promise<readonly Problem[]> =>
  from(place, 'the type check', 'packages/checks/run/types.mjs', [])
export const lintProblems = (place: Place, only: readonly string[] = []): Promise<readonly Problem[]> =>
  from(place, 'the lint check', 'packages/checks/run/lint.mjs', only)

export function newProblems(before: readonly Problem[], after: readonly Problem[]): readonly Problem[] {
  const left = new Map<string, number>(),
    key = ({ file, says }: Problem): string => `${file} ${says}`
  for (const problem of before) left.set(key(problem), (left.get(key(problem)) ?? 0) + 1)
  return after.filter((problem) => {
    const count = left.get(key(problem)) ?? 0
    left.set(key(problem), count - 1)
    return count <= 0
  })
}
