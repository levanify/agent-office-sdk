import type { ReactNode } from 'react'
import { Press } from './press.tsx'

export interface OverLink { readonly address: string; readonly file: string | undefined }
export const overLinkSays = ({ address, file }: OverLink): string => `This number comes from ${file === undefined ? `another file, ${address}` : `${file}, ${address}`}. Type over it and it no longer updates.`
export const overLinkAsks = { title: 'Type over a linked number?', yes: 'Type over it', no: 'Keep the link' } as const
interface Open { readonly link: OverLink; readonly at: { readonly x: number; readonly y: number }; readonly onOver: () => void; readonly onKeep: () => void }
export function LinkCard({ link, at, onOver, onKeep }: Open): ReactNode {
  return <div className="ao-link-card" role="alert" style={{ left: at.x, top: at.y }} onMouseDown={(event) => { event.preventDefault(); event.stopPropagation() }}>
    <p>{overLinkSays(link)}</p><div className="ao-sides"><Press says={overLinkAsks.yes} look="main" onPress={onOver} /><Press says={overLinkAsks.no} look="plain" onPress={onKeep} /></div>
  </div>
}
