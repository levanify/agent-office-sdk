export interface Stretch { readonly from: number; readonly length: number }
export function kept(length: number, wanted: number | undefined): Stretch {
  const count = wanted === undefined ? length : Math.min(length, Math.abs(Math.trunc(wanted)))
  return { from: wanted !== undefined && wanted < 0 ? length - count : 0, length: count }
}
export function left(length: number, dropped: number | undefined): Stretch {
  const count = Math.min(length, Math.abs(Math.trunc(dropped ?? 0)))
  return { from: dropped !== undefined && dropped < 0 ? 0 : count, length: length - count }
}
