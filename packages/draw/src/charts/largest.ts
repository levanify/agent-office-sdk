export function largest(numbers: Iterable<number>, least = 0): number {
  let most = least
  for (const n of numbers) if (n > most) most = n
  return most
}
