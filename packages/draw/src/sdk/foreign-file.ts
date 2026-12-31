import { refuse, type Refusal } from '@office/core'
import { attemptOr } from '@office/ooxml'
import { Result, Schema } from 'effect'

export function foreignFile<T>(read: () => T): T | Refusal {
  const given = attemptOr(read, (problem) => (Schema.isSchemaError(problem) ? problem : undefined))
  return Result.isSuccess(given)
    ? given.success
    : refuse(
        'invalid',
        'We could not read this file. It may be damaged. Open it in the program that made it, save it again, and send that',
      )
}
