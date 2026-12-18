import { NeedsPerson, type Shows } from '../artifacts/keeper.ts'
import { printOfContent } from '../store/together/transaction.ts'

interface Asked extends Shows { readonly belongsTo: unknown }
export class Confirmations {
  #all: readonly Asked[] = []
  ask(asked: Asked): void { this.#all = [...this.#all, asked] }
  settle(approved: string | undefined, files: readonly string[]): void {
    if (this.#all.length === 0) return
    const based = printOfContent({ asked: this.#all, files })
    if (approved !== based) throw new NeedsPerson({ says: [...new Set(this.#all.map((a) => a.says))].join('. '), items: this.#all.flatMap((a) => a.items) }, based)
  }
}
