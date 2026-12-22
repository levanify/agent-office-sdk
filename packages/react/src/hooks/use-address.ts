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
  const replace = (): void => {
    const address = addressNow()
    if (screenKey(address) === pathNow()) window.history.replaceState(null, '', address)
  }
  let asked = false
  goBy(office)
  write()
  let previous = office.selection()
  life.until(subscribe(write))
  life.until(
    whenPlaced(() => {
      const before = previous,
        now = office.selection()
      previous = now
      if (
        now !== undefined &&
        before?.file === now.file &&
        before.revision !== now.revision &&
        before.place !== now.place
      )
        return replace()
      if (asked) return
      asked = true
      life.after(restful, () => {
        asked = false
        replace()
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
