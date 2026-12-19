import { datesAndBonds, notCounted, waiting } from './enough-answers.data.ts'

export type Table = Readonly<Record<string, readonly (readonly [formula: string, result: string | number | boolean])[]>>
export const least = (name: string): number => (datesAndBonds.has(name) ? 60 : 12)
export class ExcelAnswers {
  readonly #found = new Map<string, Set<string>>()
  add(name: string, formula: string, result: string): void {
    const its = this.#found.get(name)
    if (its === undefined) this.#found.set(name, new Set([`${formula} ${result}`])); else its.add(`${formula} ${result}`)
  }
  addTable(table: Table): void { for (const [name, list] of Object.entries(table)) for (const [formula, result] of list) this.add(name, formula, String(result)) }
  count(name: string): number { return this.#found.get(name)?.size ?? 0 }
}
export function tooFew(names: readonly string[], count: (name: string) => number): readonly string[] {
  return names.flatMap((name): readonly string[] => {
    const has = count(name), needs = least(name), known = waiting.get(name)
    if (notCounted.has(name)) return []
    if (has >= needs) return known === undefined ? [] : [`${name} has ${has} answers now. Take it off the list of functions that wait for Excel`]
    if (known === undefined) return [`${name} has ${has} answers from Excel and needs ${needs}`]
    return has < known ? [`${name} had ${known} answers from Excel and has ${has}`] : []
  })
}
