export type FaultKind =
  | 'broken xml' | 'unknown element' | 'wrong order' | 'too many' | 'missing element' | 'unknown attribute' | 'missing attribute' | 'text not allowed'
  | 'no content type' | 'wrong content type' | 'content type without part' | 'relation without target' | 'relation without id' | 'same relation id' | 'unused part' | 'missing part' | 'bad path'
  | 'same id' | 'same name' | 'bad name' | 'number out of range' | 'facts disagree' | 'bad place' | 'chart'
export interface Fault { readonly kind: FaultKind; readonly part: string; readonly place: string; readonly message: string }
export interface Found { readonly kind: FaultKind; readonly place: string; readonly message: string }
export const found = (kind: FaultKind, place: string, message: string): Found => ({ kind, place, message })
