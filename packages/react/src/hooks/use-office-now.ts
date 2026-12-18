import { useSyncExternalStore } from 'react'
import type { Selection } from '../connection/office.ts'
import { useOffice, useOfficeView } from './use-office.ts'

export interface OfficeNow { readonly open: readonly string[]; readonly shown: string | undefined; readonly place: string | undefined; readonly selection: () => Selection | undefined }
export function useOfficeNow(): OfficeNow {
  const office = useOffice(), { tabs, screen } = useOfficeView(), shown = screen.at === 'file' ? screen.id : undefined
  const place = useSyncExternalStore(office.places.subscribe, () => shown === undefined ? undefined : office.places.view()[shown])
  return { open: tabs, shown, place, selection: office.selection }
}
