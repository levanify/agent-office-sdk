import { lastingId, record } from '@office/core'
import { z } from 'zod'
import { Target } from './outline.ts'

export const LinkId = lastingId('PdfLink', 'l_')
export type LinkId = z.infer<typeof LinkId>
export const Destination = record({ id: LinkId, target: z.int().positive() })
export const Retarget = record({ id: LinkId, before: Target, after: Target })
export type Retarget = z.infer<typeof Retarget>
export const SetLinkTarget = record({ revision: z.int().nonnegative(), ...Destination.unwrap().shape })
export type SetLinkTarget = z.input<typeof SetLinkTarget>
export interface PageLink {
  readonly id: LinkId
  readonly rect: readonly [number, number, number, number]
  readonly page: number
  readonly target: number
}
export interface LinkReader {
  readonly targets: readonly z.infer<typeof Target>[]
  readonly links: ReadonlyMap<LinkId, z.infer<typeof Target>>
}
export interface LinkWriter extends LinkReader {
  readonly repoint: (id: LinkId, page: z.infer<typeof Target>) => void
}
