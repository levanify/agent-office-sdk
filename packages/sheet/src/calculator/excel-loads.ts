import type { ErrorCode, Formula } from '../model/cell.ts'
import { typedNumber } from '../model/digits.ts'
import { excelJoins, wrongCellInput } from './cell-inputs.ts'
import { excelCounts } from './excel-counts.data.ts'
import { firstFunctions } from './first-functions.data.ts'
import { partsOf } from './formula-text.ts'
import type { Token } from './formula-tokens.ts'
import { tokensRead } from './formula-tree.ts'
import { functionNamed } from './function-list.ts'
import { laterFunctions, sheetFunctions } from './later-functions.data.ts'

interface Slip {
  readonly from: number
  readonly to: number
  readonly why: string | undefined
  readonly gives: ErrorCode
}
const largest = 9.999_999_999_999_99e307,
  smallest = 2.225_073_858_507_2e-308,
  mostLater = 254
interface Counts {
  readonly least: number
  readonly most: number
  readonly step: number
  readonly also: number | undefined
}
const isLater = (name: string): boolean => laterFunctions.has(name) || sheetFunctions.has(name)
function countsOf(name: string): Counts | undefined {
  const own = functionNamed(name),
    excel = excelCounts.get(name)
  const least = excel?.least ?? own?.least,
    most = excel?.most ?? own?.most
  if (least === undefined || most === undefined || !(firstFunctions.has(name) || isLater(name))) return undefined
  return {
    least,
    most: isLater(name) ? Math.min(most, mostLater) : most,
    step: excel?.step ?? Math.max(1, own?.again.length ?? 1),
    also: excel?.also,
  }
}
export function excelLoadsCount(name: string, count: number): boolean {
  const counts = countsOf(name)
  if (counts === undefined || count === counts.also) return true
  return count >= counts.least && count <= counts.most && (count - counts.least) % counts.step === 0
}
const counted = (count: number): string => `${count} ${count === 1 ? 'argument' : 'arguments'}`
function takes({ least, most, step, also }: Counts): string {
  const or = also === undefined ? '' : `${also}, or `
  if (step > 1) return `${or}${counted(least)} and then ${step} more at a time`
  return least === most ? counted(most) : `${least} ${most === least + 1 ? 'or' : 'to'} ${counted(most)}`
}
function isInRange(text: string): boolean {
  const number = typedNumber(text)
  return number <= largest && (number >= smallest || !/^[^eE]*[1-9]/.test(text))
}
interface Open {
  readonly at: number
  readonly called: string | undefined
  readonly commas: readonly number[]
  readonly filled: boolean
}
function slipsIn(tokens: readonly Token[]): readonly Slip[] {
  const slips: Slip[] = [],
    open: Open[] = []
  let braces = 0
  for (const [at, token] of tokens.entries()) {
    const mark = token.kind === 'mark' ? token.text : undefined,
      inside = open.at(-1)
    if (token.kind === 'number' && !isInRange(token.text))
      slips.push({
        from: at,
        to: at,
        why: `Excel takes no number above ${largest} or below ${smallest} in a formula`,
        gives: '#NUM!',
      })
    if (mark === '{') braces++
    else if (mark === '}') braces--
    if (mark === ')') {
      open.pop()
      const name = inside?.called,
        counts = name === undefined ? undefined : countsOf(name),
        count = inside === undefined || (inside.commas.length === 0 && !inside.filled) ? 0 : inside.commas.length + 1
      if (inside !== undefined && name !== undefined && counts !== undefined && !excelLoadsCount(name, count))
        slips.push({
          from: inside.at,
          to: at,
          why: `${name} takes ${takes(counts)}, this has ${count}`,
          gives: '#VALUE!',
        })
      else if (inside !== undefined && name !== undefined && count > 0) {
        const wrong = wrongCellInput(
          name,
          [inside.at + 1, ...inside.commas].map((from, i, all) => tokens.slice(from + 1, all[i + 1] ?? at)),
        )
        if (wrong !== undefined) slips.push({ from: inside.at, to: at, why: undefined, gives: '#VALUE!' })
      }
      continue
    }
    if (inside !== undefined)
      open[open.length - 1] = {
        ...inside,
        filled: inside.filled || token.kind !== 'space',
        commas: mark === ',' && braces === 0 ? [...inside.commas, at] : inside.commas,
      }
    if (mark !== '(') continue
    const before = tokens[at - 1],
      called = before?.kind === 'word' && before.called && before.sheet === undefined
    open.push({
      at: called ? at - 1 : at,
      called: called ? before.text : undefined,
      commas: [],
      filled: false,
    })
  }
  if (!excelJoins(tokens)) slips.push({ from: 0, to: tokens.length - 1, why: undefined, gives: '#VALUE!' })
  return slips
}
const templateOf = ({ parts }: Formula): string => parts.map((p) => (typeof p === 'string' ? p : '\u0002')).join('')
export function readerOfLoads(): (formula: Formula) => boolean {
  const known = new Map<string, boolean>()
  return (formula) => {
    const template = templateOf(formula),
      loads = known.get(template) ?? slipsIn(tokensRead(formula)).length === 0
    known.set(template, loads)
    return loads
  }
}
export const whyExcelCannotLoad = (formula: Formula): string | undefined =>
  slipsIn(tokensRead(formula)).find(({ why }) => why !== undefined)?.why
export function asExcelLoads(formula: Formula): Formula {
  const tokens = tokensRead(formula),
    slips = slipsIn(tokens)
  if (slips.length === 0) return formula
  const whole = slips.filter((s) => !slips.some((o) => o !== s && o.from <= s.from && o.to >= s.to)),
    kept = tokens.flatMap((token, at): readonly Token[] => {
      const slip = whole.find((s) => at >= s.from && at <= s.to)
      return slip === undefined ? [token] : at === slip.from ? [{ kind: 'error', text: slip.gives }] : []
    })
  return { ...formula, parts: partsOf(kept) }
}
