export const separate = true
export function calls() {
  const numbers = ['"3+4i"', '"-i"', '"i"', '"-1+2j"', '"1-j"', '"0"', '"0.1+0.5i"', '"1E2-1E-2j"', '1', '-2', '"2I"', '"bad"', '"4+"', '"-2i"']
  const pairs = [['km/h', 'm/s'], ['m/s', 'mph'], ['kg', 'g'], ['C', 'F'], ['F', 'K'], ['cm2', 'm^2'], ['L', 'm3'], ['Mibyte', 'bit'], ['m', 'g'], ['ha', 'm2'], ['N', 'lbf'], ['ft', 'm'], ['day', 's'], ['Wh', 'J'], ['m', 'mi']]
  return {
    CONVERT: pairs.flatMap(([from, to]) => [1, 10, -2].map((n) => `CONVERT(${n},"${from}","${to}")`)),
    COMPLEX: [-1, 0, 1, 2].flatMap((x) => [-1, 0, 1, 3].map((y) => `COMPLEX(${x},${y},"j")`)),
    ...Object.fromEntries(['IMABS', 'IMREAL', 'IMAGINARY', 'IMARGUMENT', 'IMCONJUGATE'].map((name) => [name, numbers.map((n) => `${name}(${n})`)])),
    ...Object.fromEntries(['IMSUM', 'IMPRODUCT', 'IMSUB', 'IMDIV'].map((name) => [name, numbers.flatMap((n) => ['"1+i"', '2', '"0"'].map((b) => `${name}(${n},${b})`))])),
  }
}
