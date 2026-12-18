export function earlier(a: readonly number[], b: readonly number[]): number {
  const differs = a.findIndex((n, i) => n !== b[i])
  return differs < 0 ? a.length - b.length : b[differs] === undefined ? 1 : (a[differs] ?? 0) < (b[differs] ?? 0) ? -1 : 1
}
export function asTheyStand<Item>(items: readonly Item[], orderOf: (item: Item) => readonly number[] | undefined): readonly Item[] {
  return items.map((item) => ({ item, order: orderOf(item) }))
    .sort((a, b) => (a.order === undefined || b.order === undefined ? Number(a.order === undefined) - Number(b.order === undefined) : earlier(a.order, b.order)))
    .map(({ item }) => item)
}
