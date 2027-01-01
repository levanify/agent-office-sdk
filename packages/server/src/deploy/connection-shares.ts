import { limits } from '../access/limits.data.ts'

interface Asked {
  readonly connections?: number
  readonly mostConnections?: number
}
export function sizesOf({ connections, mostConnections: most }: Asked) {
  const {
    transactions,
    transactionsAtTheDoor: door,
    transactionsOfWork: work,
    connectionsOfNews,
    fewestConnections,
  } = limits.atOnce
  if (most === undefined) return { app: connections ?? transactions, door, work }
  if (!Number.isInteger(most) || most < fewestConnections)
    throw new RangeError(`The server needs at least ${fewestConnections} connections to the database`)
  const besideNews = most - connectionsOfNews,
    shareOf = (usual: number): number =>
      Math.min(usual, Math.max(1, Math.floor((besideNews * usual) / (transactions + door + work)))),
    its = { door: shareOf(door), work: shareOf(work) }
  return { ...its, app: besideNews - its.door - its.work }
}
