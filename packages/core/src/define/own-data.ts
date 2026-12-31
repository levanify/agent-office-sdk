import * as Result from 'effect/Result'
import * as Schema from 'effect/Schema'
import * as SchemaIssue from 'effect/SchemaIssue'

export function ownData<S extends Schema.ConstraintDecoder<unknown>>(schema: S): (stored: unknown) => S['Type'] {
  const read = Schema.decodeUnknownResult(schema, { errors: 'all' })
  return (stored) => {
    const found = read(stored)
    if (Result.isFailure(found)) throw new Error('Our own data has another form', { cause: found.failure })
    return found.success
  }
}
export function otherForm(problem: unknown): SchemaIssue.Issue | undefined {
  if (Schema.isSchemaError(problem)) return problem.issue
  if (SchemaIssue.isIssue(problem)) return problem
  return problem instanceof Error && problem.cause !== undefined ? otherForm(problem.cause) : undefined
}
