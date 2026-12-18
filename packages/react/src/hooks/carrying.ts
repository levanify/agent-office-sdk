import type { DragEvent } from 'react'
import { z } from 'zod'

const kind = 'application/x-agent-office-items'
const Ids = z.array(z.string())
export const carriesItems = (event: DragEvent): boolean => event.dataTransfer.types.includes(kind)
export function carryItems(event: DragEvent, ids: readonly string[]): void {
  event.dataTransfer.setData(kind, JSON.stringify(ids))
  event.dataTransfer.effectAllowed = 'move'
}
export function itemsCarried(event: DragEvent): readonly string[] {
  const text = event.dataTransfer.getData(kind)
  return text === '' ? [] : Ids.safeParse(JSON.parse(text)).data ?? []
}
