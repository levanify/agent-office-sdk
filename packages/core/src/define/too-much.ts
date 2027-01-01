import type * as SchemaIssue from 'effect/SchemaIssue'
import { otherForm } from './own-data.ts'
import { refuse, type Refusal } from './refusal.ts'

const most = new Set(['isMaxLength', 'isLessThan', 'isLessThanOrEqualTo'].map((name) => `effect/schema/${name}`))
function isTooBig(issue: SchemaIssue.Issue): boolean {
  switch (issue._tag) {
    case 'Composite':
    case 'AnyOf':
      return issue.issues.length > 0 && issue.issues.every(isTooBig)
    case 'Pointer':
    case 'Encoding':
      return isTooBig(issue.issue)
    case 'Filter':
      return most.has(String(issue.filter.annotations?.representation?.id))
    case 'InvalidType':
    case 'InvalidValue':
    case 'MissingKey':
    case 'UnexpectedKey':
    case 'Forbidden':
    case 'OneOf':
      return false
  }
}
const tooMuch = (): Refusal<'invalid'> =>
  refuse('invalid', 'That is more than one edit can hold. Send it in several smaller ones')
export function orTooMuch<T>(resolve: () => T): T | Refusal<'invalid'> {
  try {
    return resolve()
  } catch (error) {
    const issue = otherForm(error)
    if (issue !== undefined && isTooBig(issue)) return tooMuch()
    throw error
  }
}
