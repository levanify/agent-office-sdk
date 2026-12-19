import { restsOnFiles } from '../access/still-stands.ts'
import { NeedsPerson, type Shows } from '../artifacts/keeper.ts'
import type { RestsOn } from '../store/rests-on.ts'
import { printOfContent } from '../store/together/transaction.ts'

interface Item { readonly name: string; readonly detail: string; readonly files?: readonly string[] }
interface Asked { readonly says: string; readonly items: readonly Item[]; readonly belongsTo: unknown; readonly rests: RestsOn }
const shown = (all: readonly Asked[]): Shows => ({ says: [...new Set(all.map((a) => a.says))].join('. '), items: all.flatMap((a) => a.items.map(({ name, detail }) => ({ name, detail }))) })
export class Confirmations {
  #all: readonly Asked[] = []
  ask(asked: Asked): void { this.#all = [...this.#all, asked] }
  settle(approved: string | undefined, files: readonly string[]): void {
    const all = this.#all
    if (all.length === 0) return
    const based = printOfContent({ asked: all.map(({ rests: _, ...its }) => its), files })
    if (approved !== based) throw new NeedsPerson(shown(all), based, [...all.flatMap((a) => a.rests), ...restsOnFiles(all.flatMap((a) => a.items.flatMap((i) => i.files ?? [])))])
  }
}
