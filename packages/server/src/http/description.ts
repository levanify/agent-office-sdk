import { folderEdits } from '../actions/folder-edits.ts'
import type { Registry } from '../artifacts/open-file.ts'
import type { Contract, PublishedEdit } from '../contract/published.ts'

const ofFolders = (): readonly PublishedEdit[] => Object.entries(folderEdits).map(([name, { does, takes, example }]) => ({ name, does, role: 'editor', refuses: [], input: takes, example }))
export function describeAll(contract: Contract, version: string, types: Registry): unknown {
  const edits = new Map([...types].map(([type, { edits: all }]) => [type, all.map(({ name, says, role, refuses, input, example }): PublishedEdit => ({ name, does: says, role, refuses, input, example }))]))
  return contract.describe(version, new Map([...edits, ['folder', ofFolders()]]))
}
