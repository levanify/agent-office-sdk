import { power } from '@office/core'

export interface Asset { readonly cost: number; readonly salvage: number; readonly life: number }
export const declineIn = ({ cost, salvage, life }: Asset, period: number, factor: number): number => {
  const rate = Math.min(1, factor / life), owned = cost * power(1 - rate, period - 1)
  return Math.max(0, Math.min(owned * rate, owned - salvage))
}
function fastest({ cost, salvage, life }: Asset, time: number, rate: number): number {
  let owned = cost, written = 0
  for (let age = 0; age < time && owned > salvage; age++) {
    const left = owned - salvage, straight = left / (life - age), declining = Math.min(left, owned * rate)
    if (straight > declining) return written + straight * (time - age)
    const part = declining * Math.min(time - age, 1)
    if (owned - part === owned) break
    written += part
    owned -= part
  }
  return written
}
function declined({ cost, salvage }: Asset, time: number, rate: number): number {
  const whole = Math.floor(time), owned = cost * power(1 - rate, whole)
  return cost - Math.max(salvage, owned) + Math.max(0, Math.min(owned * rate, owned - salvage)) * (time - whole)
}
export function declineBetween(asset: Asset, from: number, to: number, factor: number, may: 'switch to straight line' | 'only decline'): number {
  const { cost, salvage, life } = asset, rate = Math.min(1, factor / life)
  if (from === to) return 0
  if (cost < salvage) return may === 'only decline' || from >= 1 ? 0 : (cost - salvage) * Math.min(to - from, 1)
  if (may === 'only decline') return declined(asset, to, rate) - declined(asset, from, rate)
  const whole = Math.floor(from), owned = cost - fastest(asset, whole, rate), part = (from - whole) * Math.max(owned * rate, (owned - salvage) / (life - whole))
  return fastest({ cost: owned - part, salvage, life: life - whole }, to - from, rate)
}
