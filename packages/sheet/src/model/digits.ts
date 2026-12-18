export const digits15 = (x: number): number => Number(x.toPrecision(15))
export const withoutNoise = <Value>(value: Value): Value | number => (typeof value === 'number' ? digits15(value) : value)
