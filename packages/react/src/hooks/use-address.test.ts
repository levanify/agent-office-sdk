import { describe, expect, it } from 'vitest'
import { pathOf, screenAt } from './use-address.ts'

describe('the address bar', () => {
  it('U02 names every screen, and finds it again', () => {
    const screens = [
      { at: 'files' }, { at: 'files', folder: 'f_1' }, { at: 'file', id: 'a_1' }, { at: 'search', query: 'net debt & more?' }, { at: 'bin' }, { at: 'shared' }, { at: 'review', file: 'a_1', draft: 'd_2' }, { at: 'approval', id: 'p_3' }, { at: 'settings' },
    ] as const
    expect(screens.map((screen) => screenAt(pathOf(screen)).screen)).toEqual([...screens])
  })
  it('U02 reads the addresses that the server gives out', () => {
    expect(screenAt('http://localhost:4100/files/a_1?place=Revenue!C12')).toEqual({ screen: { at: 'file', id: 'a_1' }, place: 'Revenue!C12' })
    expect(screenAt('http://localhost:4100/files/f_1')).toEqual({ screen: { at: 'files', folder: 'f_1' }, place: undefined })
    expect(screenAt('http://localhost:4100/something/else').screen).toEqual({ at: 'files' })
  })
})
