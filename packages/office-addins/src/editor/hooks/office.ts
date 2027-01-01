import { type Lifetime } from '@office/draw/editor'
import { asked, type Asked } from '@office/draw/editor/effect'
import { Effect, Result, Schema } from 'effect'
import { readAs } from '@office/core'
import type { OfficeRuntime } from '../../model/office.ts'

export function readyOffice(lifetime: Lifetime): Asked<OfficeRuntime | undefined> {
  return Effect.gen(function* () {
    if (!('Office' in window)) return undefined
    const office = window.Office
    if (typeof office !== 'object' || !office || !('onReady' in office) || typeof office.onReady !== 'function')
      return undefined
    const onReady = readAs(
      Schema.declare((value): value is () => unknown => typeof value === 'function'),
      office.onReady,
    )
    if (Result.isFailure(onReady)) return undefined
    const ready = readAs(
      Schema.Struct({ host: Schema.NullOr(Schema.String), platform: Schema.NullOr(Schema.String) }),
      yield* asked(async () => onReady.success.call(office)),
    )
    if (Result.isFailure(ready) || !('context' in office)) return undefined
    const context = office.context
    if (typeof context !== 'object' || !context || !('document' in context) || !('requirements' in context))
      return undefined
    const document = context.document,
      requirements = context.requirements
    if (typeof document !== 'object' || !document || !('mode' in document)) return undefined
    if (typeof requirements !== 'object' || !requirements || !('isSetSupported' in requirements)) return undefined
    const supports = readAs(
      Schema.declare((value): value is (name: string, version: string) => unknown => typeof value === 'function'),
      requirements.isSetSupported,
    )
    if (Result.isFailure(supports)) return undefined
    return {
      onReady: async () => ready.success,
      context: {
        document: {
          get mode() {
            return lifetime.open && typeof document.mode === 'string' ? document.mode : 'readOnly'
          },
        },
        requirements: {
          isSetSupported: (name, version) => supports.success.call(requirements, name, version) === true,
        },
      },
    }
  })
}
