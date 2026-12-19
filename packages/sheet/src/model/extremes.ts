export function largest(numbers: Iterable<number>, least: number): number {
  let found = least
  for (const n of numbers) if (n > found) found = n
  return found
}
export function smallest(numbers: Iterable<number>, most: number): number {
  let found = most
  for (const n of numbers) if (n < found) found = n
  return found
}
export function addAll<T>(list: { readonly push: (one: T) => unknown }, more: Iterable<T>): void { for (const one of more) list.push(one) }
