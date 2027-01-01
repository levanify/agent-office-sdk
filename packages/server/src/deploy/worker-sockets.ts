export function socketsFor(workers: number, sockets: readonly string[] | undefined): readonly string[] | undefined {
  if (sockets === undefined) return undefined
  if (
    sockets.length === 0 ||
    sockets.length !== workers ||
    new Set(sockets).size !== sockets.length ||
    sockets.some((path) => !path.startsWith('/'))
  )
    throw new Error('Use one private socket per worker')
  return [...sockets]
}
