export function must<T>(found: T | undefined): T {
  if (found === undefined) throw new Error('That is not in this document')
  return found
}
