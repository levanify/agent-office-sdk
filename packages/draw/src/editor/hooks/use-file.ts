import { useSyncExternalStore } from 'react'
import type { FileHost, FileView } from '@office/core'

export const useFile = <Reader>(host: FileHost<Reader>): FileView<Reader> => useSyncExternalStore(host.subscribe, host.view)
export const usePartOfFile = <Reader, Part extends string | number | boolean | object | undefined>(host: FileHost<Reader>, part: (view: FileView<Reader>) => Part): Part => useSyncExternalStore(host.subscribe, () => part(host.view()))
