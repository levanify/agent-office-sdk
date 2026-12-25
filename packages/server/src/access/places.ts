import type { Identity, Principal } from '@agent-access/client'
import { z } from 'zod'

const begins = 'alone:'
export const isAlone = (place: string): boolean => place.startsWith(begins)
export const aloneOf = ({ person }: Identity): string => `${begins}${person.id}`
export const personAlone = (person: string): string => `person:${person}`
export const memberIn = (organisation: string, person: string): string => `member:${organisation}:${person}`
const ItsPrincipal = z.templateLiteral([
  z.enum(['person', 'member', 'group', 'organization', 'invite']),
  ':',
  z.string().min(1),
])
export const principalIn = (text: string): Principal | undefined => ItsPrincipal.safeParse(text).data
