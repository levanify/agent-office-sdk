import { refuse, type Refusal } from '@office/core'
import { Schema } from 'effect'

export function foreignFile<T>(read: () => T): T | Refusal {
  try {
    return read()
  } catch (error) {
    if (!Schema.isSchemaError(error)) throw error
    return refuse(
      'invalid',
      'We could not read this file. It may be damaged. Open it in the program that made it, save it again, and send that',
    )
  }
}
