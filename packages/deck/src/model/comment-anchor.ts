import { Schema } from 'effect'
import { UserText } from '@office/core'
import { addressOf, anchorFor, anchorOf, placeAt } from './address.ts'
import { ownerOf } from './cell-owner.ts'
import { cellPlace } from './cells.ts'
import { bodyIn } from './shape-body.ts'
import { isCovered } from './table-cells.ts'
import { tableIn } from './table-ids.ts'
import { bodyText } from './text-body.ts'

export interface Quote {
  readonly text: string
  readonly from: number
  readonly to: number
}
const quoted = /^(.+?) "(.+)"(?: ([1-9]\d{0,3}))?$/s,
  stored = /^(.*)\/q_(\d{1,4})_([^/]*)$/
type Within = Parameters<typeof placeAt>[0]

function quoteIn(deck: Within, holder: string, words: string, number: number): Quote | undefined {
  const place = placeAt(deck, holder)
  if (place?.shape === undefined) return undefined
  const text = bodyText(bodyIn(place.shape, place.cell))
  let from = text.indexOf(words)
  for (let n = 1; n < number && from >= 0; n++) from = text.indexOf(words, from + words.length)
  return from < 0 ? undefined : { text, from, to: from + words.length }
}
export function commentAnchor(deck: Within, address: string): UserText | undefined {
  const known = anchorFor(deck, address),
    [, place = '', words = '', nth = '1'] = quoted.exec(address) ?? []
  if (known !== undefined || words === '') return known
  const holder = anchorFor(deck, place),
    number = Number(nth)
  return holder === undefined || quoteIn(deck, holder, words, number) === undefined
    ? undefined
    : Schema.decodeUnknownSync(UserText)(`${holder}/q_${number}_${encodeURIComponent(words)}`)
}
function readAnchor(anchor: string) {
  const [, holder, number, words] = stored.exec(anchor) ?? []
  return holder === undefined || number === undefined || words === undefined
    ? undefined
    : { holder, number: Number(number), words: decodeURIComponent(words) }
}
export function commentHome(deck: Within, anchor: string): UserText {
  const holder = holderOf(anchor),
    { slide, shape, cell } = placeAt(deck, holder) ?? {},
    table = tableIn(shape?.shown)
  if (slide === undefined || shape === undefined || cell === undefined || table === undefined)
    return Schema.decodeUnknownSync(UserText)(anchor)
  const owner = isCovered(cellPlace(table, cell)?.element) ? ownerOf(table, cell) : undefined
  return Schema.decodeUnknownSync(UserText)(
    owner === undefined
      ? anchor
      : `${anchorOf({ slide, shape, cell: owner })}${anchor.slice(anchorOf({ slide, shape, cell }).length)}`,
  )
}
export function quoteAt(deck: Within, anchor: string): Quote | undefined {
  const read = readAnchor(commentHome(deck, anchor))
  return read === undefined ? undefined : quoteIn(deck, read.holder, read.words, read.number)
}
export function commentAddress(deck: Within, anchor: string): string | undefined {
  const home = commentHome(deck, anchor),
    read = readAnchor(home)
  if (read === undefined) return addressOf(deck, home)
  const holder = addressOf(deck, read.holder)
  if (holder === undefined || quoteAt(deck, anchor) === undefined) return holder
  return `${holder} "${read.words}"${read.number === 1 ? '' : ` ${read.number}`}`
}
export const holderOf = (anchor: string): string => readAnchor(anchor)?.holder ?? anchor
export function quotedAddress(address: string, text: string, from: number, to: number): string | undefined {
  const words = text.slice(from, to)
  if (words.trim() === '') return undefined
  let number = 1
  for (let at = text.indexOf(words); at >= 0 && at < from; at = text.indexOf(words, at + words.length)) number++
  return `${address} "${words}"${number === 1 ? '' : ` ${number}`}`
}
