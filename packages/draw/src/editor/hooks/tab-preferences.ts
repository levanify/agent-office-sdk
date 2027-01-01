import { refuse, type Refusal } from '@office/core'
import { Schema } from 'effect'

export function tabPreference<T>(key: string, schema: Schema.Codec<T, unknown>): T | Refusal | undefined {
  try {
    const text = sessionStorage.getItem(key)
    return text === null ? undefined : Schema.decodeUnknownSync(schema)(JSON.parse(text))
  } catch {
    return refuse('invalid', 'Could not read the settings for this tab')
  }
}
export function rememberInTab(key: string, data: unknown): true | Refusal {
  try {
    if (data === undefined) sessionStorage.removeItem(key)
    else sessionStorage.setItem(key, JSON.stringify(data))
    return true
  } catch {
    return refuse('not_allowed', 'This tab could not save settings')
  }
}
