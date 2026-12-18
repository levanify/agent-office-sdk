import type { z } from 'zod'
import { lastingId, lastingNumber, lastingText, trusted, type LastingIdSchema, type LastingNumberOf, type LastingNumberSchema, type LastingTextSchema } from '@office/core'

export const BlockId: LastingIdSchema<'BlockId', 'k_'> = lastingId('BlockId', 'k_')
export type BlockId = z.infer<typeof BlockId>
export const PartPath: LastingTextSchema<'PartPath'> = lastingText('PartPath', 400)
export type PartPath = z.infer<typeof PartPath>
export const StyleId: LastingTextSchema<'StyleId'> = lastingText('StyleId', 300)
export type StyleId = z.infer<typeof StyleId>
export const SlotKey: LastingTextSchema<'SlotKey'> = lastingText('SlotKey', 800)
export type SlotKey = z.infer<typeof SlotKey>
export const TextMark: LastingTextSchema<'TextMark'> = lastingText('TextMark', 40)
export type TextMark = z.infer<typeof TextMark>
export const TextOffset: LastingNumberSchema<'TextOffset'> = lastingNumber('TextOffset')
export type TextOffset = LastingNumberOf<'TextOffset'>
export const textOffset = trusted(TextOffset)

export const readBlockId = (text: string | undefined): BlockId | undefined => {
  const read = text === undefined ? undefined : BlockId.safeParse(text)
  return read?.success === true ? read.data : undefined
}
export const blockNumbered = (n: number): BlockId => BlockId.parse(`k_${n.toString(36)}`)

export function hashOf(text: string): number {
  let hash = 0x811c9dc5
  for (let i = 0; i < text.length; i++) hash = Math.imul(hash ^ text.charCodeAt(i), 0x01000193)
  return hash >>> 0
}
export const sharedName = (of: string): string => `${hashOf(of).toString(36)}x${hashOf(`${of.length} ${of}`).toString(36)}`
export const markOf = (text: string): TextMark => TextMark.parse(`${text.length.toString(36)}-${hashOf(text).toString(36)}-${hashOf(`${text.length}${text.slice(text.length >> 1)}`).toString(36)}`)
