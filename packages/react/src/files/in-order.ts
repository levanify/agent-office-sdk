import { isFile, type Entry, type Order } from '../connection/library.ts'

const timeOf = ({ at }: Entry): number => at === undefined ? 0 : new Date(at).getTime()
export function inOrder(entries: readonly Entry[], order: Order): readonly Entry[] {
  const files = entries.filter((entry) => isFile(entry.kind))
  return [...entries.filter((entry) => !isFile(entry.kind)), ...order === 'newest' ? files.toSorted((a, b) => timeOf(b) - timeOf(a)) : files]
}
