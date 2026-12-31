import { Schema } from 'effect'
import {
  idIn,
  lastingId,
  lastingNumber,
  lastingText,
  trusted,
  type LastingIdSchema,
  type LastingNumberOf,
  type LastingNumberSchema,
  type LastingTextSchema,
} from '@office/core'

export const BlockId: LastingIdSchema<'BlockId', 'k_'> = lastingId('BlockId', 'k_')
export type BlockId = typeof BlockId.Type
export const PartPath: LastingTextSchema<'PartPath'> = lastingText('PartPath', 400)
export type PartPath = typeof PartPath.Type
export const StyleId: LastingTextSchema<'StyleId'> = lastingText('StyleId', 300)
export type StyleId = typeof StyleId.Type
export const SlotKey: LastingTextSchema<'SlotKey'> = lastingText('SlotKey', 800)
export type SlotKey = typeof SlotKey.Type
export const TextMark: LastingTextSchema<'TextMark'> = lastingText('TextMark', 40)
export type TextMark = typeof TextMark.Type
export const TextOffset: LastingNumberSchema<'TextOffset'> = lastingNumber('TextOffset')
export type TextOffset = LastingNumberOf<'TextOffset'>
export const textOffset = trusted(TextOffset)

export const readBlockId = (text: string | undefined): BlockId | undefined => idIn(BlockId, 'k_', text)
export const blockNumbered = (n: number): BlockId => Schema.decodeUnknownSync(BlockId)(`k_${n.toString(36)}`)

export function hashOf(text: string): number {
  let hash = 0x811c9dc5
  for (let i = 0; i < text.length; i++) hash = Math.imul(hash ^ text.charCodeAt(i), 0x01000193)
  return hash >>> 0
}
export const sharedName = (of: string): string =>
  `${hashOf(of).toString(36)}x${hashOf(`${of.length} ${of}`).toString(36)}`
export const markOf = (text: string): TextMark =>
  Schema.decodeUnknownSync(TextMark)(
    `${text.length.toString(36)}-${hashOf(text).toString(36)}-${hashOf(`${text.length}${text.slice(text.length >> 1)}`).toString(36)}`,
  )
