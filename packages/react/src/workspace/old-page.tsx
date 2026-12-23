import type { ComponentType } from 'react'
import { report } from '../connection/failure.ts'
import { DidNotArrive, type Load } from '../controls/later.tsx'

export const later = async <Props extends object>(
  load: Load<Props>,
): Promise<{ readonly default: ComponentType<Props> }> => ({
  default: await load().catch((error: unknown) =>
    report(error, () => (given: Props) => <DidNotArrive load={load} given={given} />),
  ),
})
