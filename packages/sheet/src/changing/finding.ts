import type { RichText } from '../model/cell.ts'
import { words } from './lasting.ts'

export interface Finding { readonly find: string; readonly matchCase: boolean; readonly wholeWords: boolean }
const letter = /[\p{L}\p{N}_]/u
export function startsOf(text: string, { find, matchCase, wholeWords }: Finding): readonly number[] {
  const inside = matchCase ? text : text.toLowerCase(), wanted = matchCase ? find : find.toLowerCase(), starts: number[] = []
  if (inside.length !== text.length || wanted.length !== find.length) return []
  for (let at = inside.indexOf(wanted); at >= 0; at = inside.indexOf(wanted, at + wanted.length)) if (!wholeWords || !letter.test(text.charAt(at - 1)) && !letter.test(text.charAt(at + wanted.length))) starts.push(at)
  return starts
}
export const replaced = (text: string, starts: readonly number[], length: number, by: string): string => starts.reduceRight((now, at) => now.slice(0, at) + by + now.slice(at + length), text)
export function replacedRich(rich: RichText, starts: readonly number[], length: number, by: string): RichText {
  const runs: { readonly from: number; readonly run: RichText[number] }[] = []
  let from = 0
  for (const run of rich) { runs.push({ from, run }); from += run.text.length }
  return runs.flatMap(({ from: first, run }) => {
    const last = first + run.text.length, hits = starts.filter((at) => at < last && at + length > first)
    const text = hits.reduceRight((now, at) => now.slice(0, Math.max(0, at - first)) + (at >= first ? by : '') + now.slice(Math.min(run.text.length, at + length - first)), run.text.toString())
    return text === '' ? [] : [{ ...run, text: words(text) }]
  })
}
