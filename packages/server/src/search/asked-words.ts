import { askingWords, quarters, sameWords } from './finance-words.data.ts'

export interface AskedWord { readonly says: string; readonly same: readonly string[]; readonly begins: readonly string[] }
const most = 12, longest = 5
const single = (word: string): string => (/[^su]s$/.test(word) && word.length > 3 ? word.slice(0, -1) : word)
const keyOf = (words: readonly string[]): string => words.map(single).join(' ')
const wordsOf = (text: string): readonly string[] => text.normalize('NFKC').toLowerCase().replaceAll(/(?<=\d)[,'](?=\d{3})/g, '').match(/[\p{L}\p{N}.]+(?:[&/][\p{L}\p{N}]+)*/gu)?.map((w) => w.replaceAll(/^\.+|\.+$/g, '')).filter((w) => w !== '') ?? []
const ignored: ReadonlySet<string> = new Set(askingWords)
const same: ReadonlyMap<string, readonly string[]> = new Map(Map.groupBy(sameWords.flatMap((group) => group.map((phrase) => ({ key: keyOf(wordsOf(phrase)), group }))), (g) => g.key).entries().map(([key, all]) => [key, [...new Set(all.flatMap((g) => g.group))]]))

const otherSpelling = (word: string): readonly string[] => (/i[sz](e|ed|es|er|ing|ation|ations)$/.test(word) ? [word.replace(/i([sz])(?=(e|ed|es|er|ing|ation|ations)$)/, (_, letter: string) => (letter === 's' ? 'iz' : 'is'))] : [])
function period(word: string): AskedWord | undefined {
  const year = /^(?:fy|cy)?((?:19|20)\d\d)[aefb]?$/.exec(word)?.[1] ?? (/^(?:fy|cy)(\d\d)[aefb]?$/.exec(word)?.[1]?.padStart(4, '20'))
  if (year !== undefined) return { says: word, same: [], begins: [year, `fy${year}`, `fy${year.slice(2)}`, `cy${year}`] }
  const quarter = /^(?:q([1-4])|([1-4])q)$/.exec(word), q = quarter?.[1] ?? quarter?.[2]
  if (q !== undefined) return { says: word, same: [`${quarters[Number(q) - 1] ?? ''} quarter`, `${q}q`], begins: [`q${q}`] }
  const half = /^(?:h([12])|([12])h)$/.exec(word), h = half?.[1] ?? half?.[2]
  return h === undefined ? undefined : { says: word, same: [`${quarters[Number(h) - 1] ?? ''} half`, `${h}h`], begins: [`h${h}`] }
}
function plainWord(word: string): AskedWord {
  const parts = /^(\p{L}+)(\p{N}+)$/u.exec(word)
  return { says: word, same: [...otherSpelling(word), ...(parts === null ? [] : [`${parts[1] ?? ''} ${parts[2] ?? ''}`])], begins: [] }
}
function oneSaid(words: readonly string[], at: number): { readonly asked: readonly AskedWord[]; readonly took: number } {
  for (let took = Math.min(longest, words.length - at); took > 0; took--) {
    const said = words.slice(at, at + took), known = same.get(keyOf(said))
    if (known !== undefined) return { took, asked: [{ says: said.join(' '), same: known.filter((k) => k !== said.join(' ')), begins: [] }] }
  }
  const word = words[at] ?? '', parts = word.split(/[&/]/), when = period(word)
  if (when !== undefined) return { took: 1, asked: [when] }
  if (parts.length > 1) return { took: 1, asked: parts.flatMap((p) => askedWords(p)) }
  return { took: 1, asked: ignored.has(word) ? [] : [plainWord(word)] }
}
export function askedWords(query: string): readonly AskedWord[] {
  const words = wordsOf(query), found: AskedWord[] = []
  for (let at = 0; at < words.length && found.length < most;) { const { asked, took } = oneSaid(words, at); found.push(...asked); at += took }
  return found.length > 0 ? found.slice(0, most) : words.slice(0, most).map(plainWord)
}
