const probabilityUnits = 1e15
export function complement(area: number): number {
  const units = Math.round(area * probabilityUnits)
  return units / probabilityUnits === area ? (probabilityUnits - units) / probabilityUnits : 1 - area
}
