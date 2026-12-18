import type { UserText } from '@office/core'

export interface WordsThere { readonly text: string; readonly from: number; readonly to: number }
export interface PlaceInFile { readonly order: readonly number[]; readonly names: readonly string[]; readonly words?: WordsThere | undefined }
export interface PlaceSaid { readonly said: string; readonly gone: boolean }

const most = 48, cut = '\u2026'
const onOneLine = (text: string): readonly string[] => Array.from(text.replaceAll('\uFFFC', '').replace(/\s+/g, ' '))
function beginning(letters: readonly string[], room: number): string {
  if (letters.length <= room) return letters.join('')
  const kept = letters.slice(0, room), space = letters[room] === ' ' ? room : kept.lastIndexOf(' ')
  return `${kept.slice(0, space > 0 ? space : room).join('')}${cut}`
}
function ending(letters: readonly string[], room: number): string {
  if (letters.length <= room) return letters.join('')
  const kept = letters.slice(letters.length - room), space = letters[letters.length - room - 1] === ' ' ? 0 : kept.indexOf(' ') + 1
  return `${cut}${kept.slice(space < kept.length ? space : 0).join('')}`
}
export function wordsAround({ text, from, to }: WordsThere): string {
  const before = onOneLine(text.slice(0, from).trimStart()), marked = beginning(onOneLine(text.slice(from, to)), most), after = onOneLine(text.slice(to).trimEnd()), room = Math.max(0, most - marked.length), half = Math.floor(room / 2)
  return `${ending(before, Math.max(half, room - after.length))}${marked}${beginning(after, Math.max(room - half, room - before.length))}`.trim()
}
export const besideNumber = ({ text, from, to }: WordsThere): WordsThere | undefined => (`${text.slice(0, from)}${text.slice(to)}`.trim() === '' ? undefined : { text, from, to })
function saidOf({ names, words }: PlaceInFile): string {
  const there = words === undefined ? '' : wordsAround(words), [first = '', ...rest] = there === '' ? names : [...names.slice(0, -1), there]
  return [first.slice(0, 1).toUpperCase() + first.slice(1), ...rest].join(', ')
}
function earlier(a: readonly number[], b: readonly number[]): number {
  const differs = a.findIndex((n, i) => n !== b[i])
  return differs < 0 ? a.length - b.length : b[differs] === undefined ? 1 : (a[differs] ?? 0) < (b[differs] ?? 0) ? -1 : 1
}
export function inFileOrder<Item extends { readonly at: UserText }>(items: readonly Item[], placeOf: (at: UserText) => PlaceInFile | undefined): readonly (Item & PlaceSaid)[] {
  return items.map((item) => ({ item, place: placeOf(item.at) }))
    .sort((a, b) => (a.place === undefined || b.place === undefined ? Number(a.place === undefined) - Number(b.place === undefined) : earlier(a.place.order, b.place.order)))
    .map(({ item, place }) => ({ ...item, said: place === undefined ? 'Its place is gone' : saidOf(place), gone: place === undefined }))
}
