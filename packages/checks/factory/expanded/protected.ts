import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { locked } from './catalog-digests.data.ts'

export const fingerprint = (value: string): string => createHash('sha256').update(value).digest('hex')
export async function original(repository: string, name: string): Promise<string> {
  const content = await readFile(join(repository, 'docs/coverage', name), 'utf8')
  if (fingerprint(content) !== locked.get(name))
    throw new Error(
      name + ' differs from the protected scope. Preserve the baseline and record new evidence separately',
    )
  return content
}
