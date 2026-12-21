import { lastingId, PersonId } from '@office/core'
import { z } from 'zod'

const assetId = lastingId('ProtectedAsset', 'p_')
const members = z.array(PersonId).max(64)
const files = z.array(assetId).max(64)

export function referenceIds(kind: 'file' | 'person', display: string | null): readonly string[] | undefined {
  if (display === null) return []
  const selected = display.split(',', 65)
  const parsed = (kind === 'file' ? files : members).safeParse(selected)
  return parsed.success && new Set(selected).size === selected.length ? parsed.data : undefined
}
