export const separate = true
export function calls() {
  const sample = (name, inputs) => inputs.flatMap((parameters) => [[1, 1], [1, 2], [2, 1], [2, 2], [3, 1], [3, 2]].map(([r, c]) => `INDEX(${name}(${parameters}),${r},${c})`))
  return {
    AREAS: ['AREAS(K1)', 'AREAS(K1:M3)', 'AREAS((K1:K3,L1:M2))', 'AREAS((K1,K2,K3))'],
    FORMULATEXT: ['FORMULATEXT(D1)', 'FORMULATEXT(D3)', 'FORMULATEXT(S1)', 'FORMULATEXT(D1:D3)'],
    CHOOSECOLS: sample('CHOOSECOLS', ['K1:M3,1,2', 'K1:M3,-1,1', 'K1:M3,1,1']),
    CHOOSEROWS: sample('CHOOSEROWS', ['K1:M3,2,3,1', 'K1:M3,-1,1,2', 'K1:M3,3,1,1']),
    EXPAND: sample('EXPAND', ['K1:L2,3,2', 'K1:K2,3,2,17', 'K1:K2,3,2,"filled"']),
    WRAPCOLS: sample('WRAPCOLS', ['K1:K5,3', 'K1:K5,3,4', '{1,2,3,4,5},3,"filled"']),
    WRAPROWS: sample('WRAPROWS', ['K1:K5,2', 'K1:K5,2,4', '{1,2,3,4,5},2,"filled"']),
  }
}
