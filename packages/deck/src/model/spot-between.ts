export function spotBetween(ids: readonly (string | undefined)[], after: string | undefined, before: string | undefined, mine: string): number | undefined {
  const start = after === undefined ? 0 : ids.indexOf(after) + 1, end = before === 'end' ? ids.length : before === undefined ? -1 : ids.indexOf(before)
  if (after !== undefined && start === 0) return undefined
  if (end <= start) return start
  const next = ids.slice(start, end).findIndex((id) => id !== undefined && id > mine)
  return next < 0 ? end : start + next
}
