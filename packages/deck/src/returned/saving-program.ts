import { elementsOf, everyElement, localName, textOf } from '@office/ooxml'
import type { DeckReader } from '../model/deck.ts'

export interface Program { readonly name: string; readonly keepsItAll: boolean }
const nameIn = (deck: DeckReader): string => {
  const path = deck.related('', 'extended-properties'), tree = path === undefined ? undefined : deck.tree(path)
  return tree === undefined ? '' : textOf(elementsOf(tree).find((e) => localName(e.name) === 'Application')).trim()
}
export function savedBy(gave: DeckReader, came: DeckReader): Program {
  const name = nameIn(came), rewrites = /office|collabora|keynote|google|wps|impress/i.test(name) && !/^microsoft/i.test(name)
  return { name: name === '' ? 'another program' : name.split('/')[0] ?? name, keepsItAll: !rewrites && (/^microsoft/i.test(name) || name === nameIn(gave)) }
}
export const wordsIn = (text: string): readonly string[] => text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []
export const valuesIn = (tree: Parameters<typeof everyElement>[0], names: readonly string[]): readonly string[] => [...everyElement(tree)].flatMap((e) => (names.includes(e.name) ? [textOf(e)] : []))
