import { useState, useSyncExternalStore } from 'react'
import { Lifetime } from '@office/draw/editor'
import { pathOf, screenAt } from '../connection/addresses.ts'
import type { Office } from '../connection/office.ts'

const goBy = (office: Office): void => {
  const { screen, place } = screenAt(window.location.href)
  if (screen.at === 'file') office.open(screen.id, place)
  else office.show(screen)
}
const restful = 400
const inStep = (office: Office) => (): (() => void) => {
  const life = new Lifetime(),
    { subscribe } = office,
    { subscribe: whenPlaced } = office.places
  const addressNow = (): string => {
    const { screen } = office.view(),
      place = office.selection()?.place,
      path = pathOf(screen)
    return place === undefined ? path : `${path}?place=${encodeURIComponent(place)}`
  }
  const pathNow = (): string => screenKey(window.location.href)
  const write = (): void => {
    if (screenKey(addressNow()) !== pathNow()) window.history.pushState(null, '', addressNow())
  }
  const replace = (file: string): void => {
    if (office.selection()?.file !== file) return
    const address = addressNow()
    if (screenKey(address) === pathNow()) window.history.replaceState(null, '', address)
  }
  const pending = new Set<string>()
  goBy(office)
  write()
  let previous = office.displayedPlace()
  life.until(subscribe(write))
  life.until(
    whenPlaced(() => {
      const before = previous,
        now = office.displayedPlace()
      previous = now
      if (now === undefined || (before?.file === now.file && before.place === now.place)) return
      if (before?.file === now.file && before.version !== now.version) return replace(now.file)
      if (pending.has(now.file)) return
      pending.add(now.file)
      life.after(restful, () => {
        pending.delete(now.file)
        replace(now.file)
      })
    }),
  )
  life.listen<WindowEventMap, 'popstate'>(window, 'popstate', () => {
    goBy(office)
  })
  return life.close
}
const screenKey = (address: string): string => pathOf(screenAt(address).screen)
const nothing = (): (() => void) => () => undefined
export function useAddress(office: Office, on: boolean): void {
  const [follow] = useState(() => (on ? inStep(office) : nothing))
  useSyncExternalStore(follow, () => undefined)
}
