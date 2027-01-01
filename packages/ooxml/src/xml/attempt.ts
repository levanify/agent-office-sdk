import { Result } from 'effect'

type Kind<E> = abstract new (...given: never[]) => E

export const attemptOr = <T, E>(work: () => T, known: (problem: unknown) => E | undefined): Result.Result<T, E> =>
  Result.try({
    try: work,
    catch: (problem) => {
      const expected = known(problem)
      if (expected === undefined) throw problem
      return expected
    },
  })
export const attempt = <T, E extends readonly unknown[]>(
  work: () => T,
  ...kinds: { readonly [I in keyof E]: Kind<E[I]> }
): Result.Result<T, E[number]> =>
  attemptOr(work, (problem) => {
    for (const kind of kinds) if (problem instanceof kind) return problem
    return undefined
  })
