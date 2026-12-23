import { refuse, type Refusal } from '@office/core'

const selection = /^pages\s+(.+)$/i,
  stretch = /^(\d{1,9})(?:\s*[-\u2013]\s*(\d{1,9}))?$/
export const isPageSelection = (place: string): boolean => /^pages?\s+\d/i.test(place.trim())
export function chosenPages(place: string, count: number): readonly number[] | Refusal<'invalid'> | undefined {
  const asked = selection.exec(place.trim())?.[1]
  if (asked === undefined || !/^\d/.test(asked)) return undefined
  const chosen = new Set<number>()
  for (const part of asked.split(',')) {
    const [, first, last = first] = stretch.exec(part.trim()) ?? [],
      from = Number(first),
      to = Number(last)
    if (first === undefined || from < 1 || to < from || to > count) return wrongPages(count)
    for (let page = from; page <= to; page++) {
      if (chosen.has(page)) return wrongPages(count)
      chosen.add(page)
    }
  }
  return [...chosen].map((page) => page - 1)
}
const wrongPages = (count: number): Refusal<'invalid'> =>
  refuse('invalid', `Name each page once, from 1 through ${count}, such as "pages 2-4, 6"`)
