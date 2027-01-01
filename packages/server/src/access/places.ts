import type { Identity, Principal } from '@agent-access/client'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'

const begins = 'alone:'
export const isAlone = (place: string): boolean => place.startsWith(begins)
export const aloneOf = ({ person }: Identity): string => `${begins}${person.id}`
export const personAlone = (person: string): string => `person:${person}`
export const memberIn = (organisation: string, person: string): string => `member:${organisation}:${person}`
const ItsPrincipal = Schema.TemplateLiteral([
  Schema.Literals(['person', 'member', 'group', 'organization', 'invite']),
  ':',
  Schema.String.check(Schema.isMinLength(1)),
])
export const principalIn = (text: string): Principal | undefined => Result.getOrUndefined(readAs(ItsPrincipal, text))
