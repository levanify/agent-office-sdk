import type { PersonHere } from '@office/core'
import type { Entered } from '../store/together/transaction.ts'

export interface Here {
  readonly artifact: string
  readonly branch: string
  readonly key: string
  readonly who: Entered
  readonly id: string
}
export const personHere = ({ who, id }: Here, place: string | undefined): PersonHere => ({
  id: who.person_id,
  name: who.person,
  colour: who.colour,
  connection: id,
  ...(place === undefined ? {} : { place }),
})
