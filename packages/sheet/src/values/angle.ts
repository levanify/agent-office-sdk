export function angle(x: number, y: number): number {
  const a = Math.abs(x), b = Math.abs(y), slope = Math.min(a, b) / Math.max(a, b)
  const nearDiagonal = slope > Math.sqrt(2) - 1, t = nearDiagonal ? (slope - 1) / (slope + 1) : slope
  let series = 0
  for (let odd = 43; odd >= 1; odd -= 2) series = 1 / odd - t * t * series
  const acute = (nearDiagonal ? Math.PI / 4 : 0) + t * series
  const first = a < b ? Math.PI / 2 - acute : acute, upper = x < 0 ? Math.PI - first : first
  return y < 0 ? -upper : upper
}
