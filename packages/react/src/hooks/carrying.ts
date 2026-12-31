import type { DragEvent } from 'react'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'

const kind = 'application/x-agent-office-items'
const Ids = Schema.Array(Schema.String)
export const carriesItems = (event: DragEvent): boolean => event.dataTransfer.types.includes(kind)
export function carryItems(event: DragEvent, ids: readonly string[]): void {
  event.dataTransfer.setData(kind, JSON.stringify(ids))
  event.dataTransfer.effectAllowed = 'move'
}
export function itemsCarried(event: DragEvent): readonly string[] {
  const text = event.dataTransfer.getData(kind)
  return text === '' ? [] : (Result.getOrUndefined(readAs(Ids, JSON.parse(text))) ?? [])
}
