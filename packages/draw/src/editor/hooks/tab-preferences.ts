import { refuse, type Refusal } from '@office/core'
import type { z } from 'zod'

export function tabPreference<T>(key: string, schema: z.ZodType<T>): T | Refusal | undefined {
  try {
    const text = sessionStorage.getItem(key)
    return text === null ? undefined : schema.parse(JSON.parse(text))
  } catch { return refuse('invalid', 'Could not read the settings for this tab') }
}
export function rememberInTab(key: string, data: unknown): true | Refusal {
  try {
    if (data === undefined) sessionStorage.removeItem(key)
    else sessionStorage.setItem(key, JSON.stringify(data))
    return true
  } catch { return refuse('not_allowed', 'This tab could not save settings') }
}
