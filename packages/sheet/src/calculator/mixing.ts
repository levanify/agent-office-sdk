const part = (hex: string, at: number): number => Number.parseInt(hex.slice(at, at + 2), 16)
export function mixed(from: string, to: string, share: number): string {
  const near = Math.min(1, Math.max(0, share)),
    one = (at: number): string => {
      const level = Math.round(part(from, at) + (part(to, at) - part(from, at)) * near),
        hex = level.toString(16)
      return hex.padStart(2, '0').toUpperCase()
    }
  return `#${one(1)}${one(3)}${one(5)}`
}
