import { useSyncExternalStore } from 'react'
import { Lifetime } from '@office/draw/editor'

const minute = 60_000
const eachMinute = (listener: () => void): (() => void) => { const life = new Lifetime(); life.every(minute, listener); return life.close }
const thisMinute = (): number => Math.floor(Date.now() / minute) * minute
export const useNow = (): number => useSyncExternalStore(eachMinute, thisMinute)

export function timeOf(at: string): string { return new Intl.DateTimeFormat(undefined, { hour: '2-digit', minute: '2-digit' }).format(new Date(at)) }
export function dayOf(at: string, now: number): string {
  const day = (time: number): string => new Intl.DateTimeFormat('en-CA').format(time), then = new Date(at).getTime()
  if (day(then) === day(now)) return 'Today'
  if (day(then) === day(now - 1_440 * minute)) return 'Yesterday'
  return new Intl.DateTimeFormat(undefined, { weekday: 'short', day: 'numeric', month: 'short', ...(new Date(then).getFullYear() === new Date(now).getFullYear() ? {} : { year: 'numeric' }) }).format(then)
}
export function agoFrom(at: string, now: number): string {
  const passed = Math.floor((now - new Date(at).getTime()) / minute)
  if (passed < 1) return 'just now'
  if (passed < 60) return `${passed} min ago`
  return `${dayOf(at, now)}, ${timeOf(at)}`
}
