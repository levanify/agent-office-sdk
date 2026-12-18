import { appendFile, mkdir, readFile } from 'node:fs/promises'
import { dirname } from 'node:path'
import { z } from 'zod'

const Entry = z.object({ what: z.enum(['deleted', 'moved', 'back']), organisation: z.string(), at: z.string() }).readonly()
export type Entry = z.infer<typeof Entry>
export interface OutsideList { readonly write: (what: Entry['what'], organisation: string, at: Date) => Promise<void>; readonly lastOfEach: () => Promise<readonly Entry[]> }
export class CannotReadList extends Error {}
function entryIn(line: string, number: number): Entry {
  try { return Entry.parse(JSON.parse(line)) } catch (error) { throw new CannotReadList(`Line ${number} of the list of organisations that were deleted or have moved cannot be read. The server does not start without it. Repair the line first`, { cause: error }) }
}
async function lastOfEach(file: string): Promise<readonly Entry[]> {
  const text = await readFile(file, 'utf8').catch((error: unknown) => { if (typeof error === 'object' && error !== null && 'code' in error && error.code === 'ENOENT') return ''; throw error })
  return [...new Map(text.split('\n').flatMap((line, i) => (line === '' ? [] : [entryIn(line, i + 1)])).map((entry) => [entry.organisation, entry])).values()]
}
export const outsideListIn = (file: string): OutsideList => ({
  write: async (what, organisation, at) => {
    await mkdir(dirname(file), { recursive: true })
    await appendFile(file, `${JSON.stringify({ what, organisation, at: at.toISOString() })}\n`, { flush: true })
  },
  lastOfEach: () => lastOfEach(file),
})
