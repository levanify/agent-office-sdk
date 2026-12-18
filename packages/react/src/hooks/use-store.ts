import { useSyncExternalStore } from 'react'

export interface Followed<T> { readonly subscribe: (listener: () => void) => () => void; readonly view: () => T }
export const useStore = <T>(store: Followed<T>): T => useSyncExternalStore(store.subscribe, store.view)
export const usePart = <T, Part extends string | number | boolean | object | undefined>(store: Followed<T>, part: (view: T) => Part): Part => useSyncExternalStore(store.subscribe, () => part(store.view()))
