import { useState, useSyncExternalStore } from 'react'
import { Lifetime } from '@office/draw/editor'
import type { Office, Screen } from '../connection/office.ts'

export function pathOf(screen: Screen): string {
  switch (screen.at) {
    case 'files': return screen.folder === undefined ? '/' : `/folders/${encodeURIComponent(screen.folder)}`
    case 'file': return `/files/${encodeURIComponent(screen.id)}`
    case 'search': return `/search?for=${encodeURIComponent(screen.query)}`
    case 'bin': return '/bin'
    case 'shared': return '/shared'
    case 'review': return `/review/${encodeURIComponent(screen.file)}?draft=${encodeURIComponent(screen.draft)}`
    case 'approval': return `/approve/${encodeURIComponent(screen.id)}`
    case 'settings': return '/settings'
  }
}
export function screenAt(address: string): { readonly screen: Screen; readonly place: string | undefined } {
  const { pathname, searchParams } = new URL(address, 'https://office.invalid'), [, first = '', second = ''] = pathname.split('/').map(decodeURIComponent)
  const place = searchParams.get('place') ?? undefined
  if (first === 'files' && second !== '') return second.startsWith('a_') ? { screen: { at: 'file', id: second }, place } : { screen: { at: 'files', folder: second }, place: undefined }
  if (first === 'folders' && second !== '') return { screen: { at: 'files', folder: second }, place: undefined }
  if (first === 'review' && second !== '') return { screen: { at: 'review', file: second, draft: searchParams.get('draft') ?? '' }, place: undefined }
  if (first === 'approve' && second !== '') return { screen: { at: 'approval', id: second }, place: undefined }
  if (first === 'search') return { screen: { at: 'search', query: searchParams.get('for') ?? '' }, place: undefined }
  if (first === 'shared') return { screen: { at: 'shared' }, place: undefined }
  if (first === 'bin') return { screen: { at: 'bin' }, place: undefined }
  if (first === 'settings') return { screen: { at: 'settings' }, place: undefined }
  return { screen: { at: 'files' }, place: undefined }
}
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
