export const plainNumber = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/
export const signedNumber = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/
export function renameCalls(piece: string, nameOf: (name: string) => string | undefined): string | undefined {
  const unknown: string[] = []
  const named = piece.replaceAll(
    /([A-Za-z_][\w.]*)(\s*\()?/g,
    (all: string, name: string, open: string | undefined) => {
      if (open === undefined) return all
      const own = nameOf(name)
      if (own === undefined) unknown.push(name)
      return `${own ?? name}${open}`
    },
  )
  return unknown.length === 0 ? named : undefined
}
