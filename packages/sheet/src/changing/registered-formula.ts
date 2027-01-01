import { workbookRegistration, type Refusal } from '@office/core'
import { compileRegistration } from '../calculator/registered-expression.ts'

export const signatureOf = workbookRegistration.signatureOf
export type Signature = typeof signatureOf.Type
export function registeredFormula(
  name: string,
  expression: string,
  signature: Signature,
): string | Refusal<'bad_name' | 'invalid' | 'unsupported'> {
  const checked = compileRegistration(name, expression, signature)
  return 'formula' in checked ? checked.formula : checked
}
