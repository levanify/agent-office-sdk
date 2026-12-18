import { useState, useSyncExternalStore } from 'react'
import { Lifetime } from '@office/draw/editor'
import { pathOf, screenAt } from '../connection/addresses.ts'
import type { Office } from '../connection/office.ts'

const goBy = (office: Office): void => {
  const { screen, place } = screenAt(window.location.href)
  if (screen.at === 'file') office.open(screen.id, place); else office.show(screen)
}
const restful = 400
const inStep = (office: Office) => (): (() => void) => {
  const life = new Lifetime(), { subscribe } = office, { subscribe: whenPlaced } = office.places
  const addressNow = (): string => { const { screen } = office.view(), place = office.selection()?.place, path = pathOf(screen); return place === undefined ? path : `${path}?place=${encodeURIComponent(place)}` }
  const pathNow = (): string => screenKey(window.location.href)
  const write = (): void => { if (screenKey(addressNow()) !== pathNow()) window.history.pushState(null, '', addressNow()) }
  let asked = false
  goBy(office)
  write()
  life.until(subscribe(write))
  life.until(whenPlaced(() => {
    if (asked) return
    asked = true
    life.after(restful, () => { asked = false; if (screenKey(addressNow()) === pathNow()) window.history.replaceState(null, '', addressNow()) })
  }))
  life.listen<WindowEventMap, 'popstate'>(window, 'popstate', () => { goBy(office) })
  return life.close
}
const screenKey = (address: string): string => pathOf(screenAt(address).screen)
const nothing = (): (() => void) => () => undefined
export function useAddress(office: Office, on: boolean): void {
  const [follow] = useState(() => on ? inStep(office) : nothing)
  useSyncExternalStore(follow, () => undefined)
}
