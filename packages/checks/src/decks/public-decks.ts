import { readdirSync, readFileSync, statSync } from 'node:fs'
import { basename, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { isRefusal } from '@office/core'
import { openSnapshot, readOffice, type DeckReader } from '@office/deck'
import { OfficePackage, textOfBytes } from '@office/ooxml'

const root = fileURLToPath(new URL('../../../../reference/', import.meta.url)),
  folders = ['apache-poi/test-data', 'betteroffice']
export interface PublicDeck {
  readonly name: string
  readonly snapshot: Uint8Array
  readonly deck: DeckReader
}
export function publicDecks(): readonly PublicDeck[] {
  return folders
    .flatMap((folder) =>
      readdirSync(join(root, folder), { recursive: true, encoding: 'utf8' }).map((p) => join(folder, p)),
    )
    .filter(
      (p) => /\.(pptx|pptm|potx|ppsx)$/.test(p) && !p.includes('node_modules') && statSync(join(root, p)).isFile(),
    )
    .sort()
    .flatMap((name) => {
      const arrived = opened(new Uint8Array(readFileSync(join(root, name))), basename(name))
      return arrived === undefined ? [] : [{ name, snapshot: arrived, deck: openSnapshot(arrived) }]
    })
}
function opened(bytes: Uint8Array, name: string): Uint8Array | undefined {
  const arrived = readOffice(bytes, name)
  return isRefusal(arrived) ? undefined : arrived.snapshot
}
export function slidesIn(bytes: Uint8Array, deck: DeckReader): readonly string[] {
  const file = OfficePackage.open(bytes)
  return deck.slides.map((s) =>
    textOfBytes(file.bytes(s.path) ?? new Uint8Array())
      .replace(/ xmlns:\w+="[^"]*"/g, '')
      .replace(/<([\w:]+)((?:\s[^<>]*)?)><\/\1>/g, '<$1$2/>'),
  )
}
export const transitionsIn = (xml: string): string =>
  (xml.match(/<p:transition\b(?:[^>]*\/>|[^]*?<\/p:transition>)/g) ?? []).join('')
export const timingIn = (xml: string): string => /<p:timing\b[^]*<\/p:timing>/.exec(xml)?.[0] ?? ''
export const targetsIn = (xml: string): readonly string[] =>
  [...timingIn(xml).matchAll(/ spid="(\w+)"/g)].map((m) => m[1] ?? '')
export const numbersIn = (xml: string): ReadonlySet<string> =>
  new Set([...xml.matchAll(/<p:cNvPr [^>]*?\bid="(\w+)"/g)].map((m) => m[1] ?? ''))
export const wordsIn = (xml: string): string => [...xml.matchAll(/<a:t>([^<]*)/g)].map((m) => m[1] ?? '').join('')
