export const digits15 = (n: number): number => (Number.isFinite(n) ? Number(n.toPrecision(15)) : n)
export const same = (a: number, b: number): boolean => a === b || digits15(a) === digits15(b)
