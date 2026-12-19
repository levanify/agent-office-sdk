import { stateWords } from '@office/core'

export interface Doubt { readonly place: string; readonly state: string; readonly lastKnown?: string | number | boolean | null; readonly now?: string; readonly from?: string; readonly confirmable?: true; readonly formulaRemoved?: true }
const mostShown = 2_000
const field = (value: string | number | boolean | null | undefined): string => {
  const text = String(value ?? ''), safe = typeof value === 'string' && /^[=+\-@\t\r]/.test(text) && Number.isNaN(Number(text)) ? `'${text}` : text
  return `"${safe.replaceAll('"', '""')}"`
}
export const doubtInWords = ({ state, lastKnown, now, formulaRemoved }: Doubt): string =>
  [`${stateWords[state] ?? state}${lastKnown === undefined || lastKnown === null ? '' : `, shown as ${lastKnown}`}`, ...(now === undefined ? [] : [`now ${now}`]), ...(formulaRemoved === true ? ['its formula is left out'] : [])].join(', ')
export const doubtsToConfirm = (doubts: readonly Doubt[]): readonly { readonly name: string; readonly detail: string }[] =>
  [...doubts.slice(0, mostShown).map((d) => ({ name: d.place, detail: doubtInWords(d) })), ...(doubts.length > mostShown ? [{ name: `And ${doubts.length - mostShown} more`, detail: 'The list that comes with the file has all of them' }] : [])]
export function listOfDoubts(doubts: readonly Doubt[]): Uint8Array {
  const rows = [['Place', 'What we know', 'Shown as', 'What its source says now', 'From', 'Formula left out'], ...doubts.map((d) => [d.place, stateWords[d.state] ?? d.state, d.lastKnown, d.now, d.from, d.formulaRemoved === true ? 'yes' : ''])]
  return new TextEncoder().encode(`\uFEFF${rows.map((row) => `${row.map(field).join(',')}\r\n`).join('')}`)
}
