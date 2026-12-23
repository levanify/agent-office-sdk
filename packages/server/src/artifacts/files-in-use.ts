import type { HeldFile } from './held.ts'
import type { Admitted } from './open-files.ts'

export class FilesInUse {
  readonly #coming: Admitted[] = []
  readonly #used = new Set<HeldFile>()
  readonly arrives = (one: Admitted): void => {
    this.#coming.push(one)
  }
  readonly uses = (held: HeldFile): void => {
    if (!this.#used.has(held)) held.enters()
    this.#used.add(held)
  }
  leave(): void {
    for (const { leaves } of this.#coming) leaves()
    for (const held of this.#used) held.leaves()
  }
}
