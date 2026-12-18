import { copyFile, readFile, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import type { Place } from '../closed/fresh-copy.ts'
import type { Fault } from './faults.data.ts'

const cases = fileURLToPath(new URL('./cases/', import.meta.url))
export const hiddenCase = ({ name, file }: Fault): string => `${dirname(file)}/${name}.test.ts`

export function withFault(text: string, { name, file, from, to }: Fault): string {
  const times = text.split(from).length - 1
  if (times !== 1) throw new Error(`The fault ${name} does not fit any more: its text is ${times} times in ${file}. Choose its text again`)
  return text.replace(from, () => to)
}
export async function plant({ folder }: Place, fault: Fault): Promise<() => Promise<void>> {
  const at = join(folder, fault.file), text = await readFile(at, 'utf8')
  await writeFile(at, withFault(text, fault))
  return () => writeFile(at, text)
}
export async function putHiddenCases({ folder }: Place, faults: readonly Fault[]): Promise<void> {
  for (const fault of faults) await copyFile(join(cases, `${fault.name}.txt`), join(folder, hiddenCase(fault)))
}
