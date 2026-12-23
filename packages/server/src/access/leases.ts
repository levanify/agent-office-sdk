import { limits } from './limits.data.ts'

export interface Owner {
  readonly organisation_id: string
  readonly person_id: string
}
export function hasRoom(owners: Iterable<Owner>, { organisation_id: organisation, person_id: person }: Owner): boolean {
  let ofOrganisation = 0,
    ofPerson = 0
  for (const owner of owners)
    if (owner.organisation_id === organisation) {
      ofOrganisation++
      if (owner.person_id === person) ofPerson++
    }
  return ofPerson < limits.atOnce.sessionsOfOnePerson && ofOrganisation < limits.atOnce.sessionsOfOneOrganisation
}

export class Leases<T extends { readonly until: number }> {
  readonly #all = new Map<string, { readonly owner: Owner; readonly state: T }>()
  at(key: string, now: number): T | undefined {
    for (const [name, { state }] of this.#all) if (state.until <= now) this.#all.delete(name)
    return this.#all.get(key)?.state
  }
  hasRoomFor(owner: Owner): boolean {
    return hasRoom(
      [...this.#all.values()].map((lease) => lease.owner),
      owner,
    )
  }
  readonly set = (key: string, owner: Owner, state: T): void => {
    this.#all.set(key, { owner, state })
  }
  end(key: string): void {
    this.#all.delete(key)
  }
}
