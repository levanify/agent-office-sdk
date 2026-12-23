import { refuse, type Refusal } from '@office/core'
import { z } from 'zod'

export function foreignFile<T>(read: () => T): T | Refusal {
  try {
    return read()
  } catch (error) {
    if (!(error instanceof z.ZodError)) throw error
    return refuse(
      'invalid',
      'We could not read this file. It may be damaged. Open it in the program that made it, save it again, and send that',
    )
  }
}
