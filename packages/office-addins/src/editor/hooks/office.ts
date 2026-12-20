import type { Lifetime } from '@office/draw/editor'
import { z } from 'zod'
import type { OfficeRuntime } from '../../model/office.ts'

export async function readyOffice(lifetime: Lifetime): Promise<OfficeRuntime | undefined> {
  if (!('Office' in window)) return undefined
  const office = window.Office
  if (typeof office !== 'object' || !office || !('onReady' in office) || typeof office.onReady !== 'function') return undefined
  const onReady = z.custom<() => unknown>((value) => typeof value === 'function').safeParse(office.onReady)
  if (!onReady.success) return undefined
  const ready = z.object({ host: z.string().nullable(), platform: z.string().nullable() }).safeParse(await onReady.data.call(office))
  if (!ready.success || !('context' in office)) return undefined
  const context = office.context
  if (typeof context !== 'object' || !context || !('document' in context) || !('requirements' in context)) return undefined
  const document = context.document, requirements = context.requirements
  if (typeof document !== 'object' || !document || !('mode' in document)) return undefined
  if (typeof requirements !== 'object' || !requirements || !('isSetSupported' in requirements)) return undefined
  const supports = z.custom<(name: string, version: string) => unknown>((value) => typeof value === 'function').safeParse(requirements.isSetSupported)
  if (!supports.success) return undefined
  return {
    onReady: async () => ready.data,
    context: {
      document: { get mode() { return lifetime.open && typeof document.mode === 'string' ? document.mode : 'readOnly' } },
      requirements: { isSetSupported: (name, version) => supports.data.call(requirements, name, version) === true },
    },
  }
}
