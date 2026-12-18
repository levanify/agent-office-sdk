import { useSyncExternalStore } from 'react'
import { Lifetime } from '@office/draw/editor'

const minute = 60_000
const eachMinute = (listener: () => void): (() => void) => { const life = new Lifetime(); life.every(minute, listener); return life.close }
const thisMinute = (): number => Math.floor(Date.now() / minute) * minute
export const useNow = (): number => useSyncExternalStore(eachMinute, thisMinute)

export interface Moments { readonly time: (at: string) => string; readonly day: (at: string) => string; readonly ago: (at: string) => string }
export function momentsAround(now: number): Moments {
  const clock = new Intl.DateTimeFormat(undefined, { hour: '2-digit', minute: '2-digit' }), calendar = new Intl.DateTimeFormat('en-CA'), thisYear = new Date(now).getFullYear()
  const near = new Intl.DateTimeFormat(undefined, { weekday: 'short', day: 'numeric', month: 'short' }), far = new Intl.DateTimeFormat(undefined, { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' })
  const today = calendar.format(now), yesterday = calendar.format(now - 1_440 * minute), time = (at: string): string => clock.format(new Date(at))
  const day = (at: string): string => {
    const then = new Date(at), its = calendar.format(then)
    if (its === today) return 'Today'
    return its === yesterday ? 'Yesterday' : (then.getFullYear() === thisYear ? near : far).format(then)
  }
  const ago = (at: string): string => {
    const passed = Math.floor((now - new Date(at).getTime()) / minute)
    if (passed < 1) return 'just now'
    return passed < 60 ? `${passed} min ago` : `${day(at)}, ${time(at)}`
  }
  return { time, day, ago }
}
export const useMoments = (): Moments => momentsAround(useNow())
