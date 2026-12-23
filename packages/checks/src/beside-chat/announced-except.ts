import { doc } from '@office/doc'
import { ownList, type Announced } from '@office/server'

export async function announcedExcept(hidden?: string): Promise<Announced> {
  const { announced, able } = await ownList(),
    edits = doc.edits
      .filter(({ role }) => role !== 'owner')
      .map(({ name }) => [`edit document ${name}`, '2026-12-22'] as const),
    left = hidden === undefined ? undefined : `edit document ${hidden}`
  return {
    announced: Object.fromEntries(
      [...edits, ...Object.entries(announced)].filter(
        ([name]) => left === undefined || (name !== left && !name.startsWith(`${left} `)),
      ),
    ),
    able,
  }
}
