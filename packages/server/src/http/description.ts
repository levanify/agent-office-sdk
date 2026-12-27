import { renaming } from '../actions/edit-listing.ts'
import { folderEdits } from '../actions/folder-edits.ts'
import type { EditListing } from '../artifacts/open-file.ts'
import type { Registry } from '../artifacts/registry.ts'
import type { Contract, PublishedEdit } from '../contract/published.ts'

interface Routed {
  readonly routes: readonly { readonly method: string; readonly path: string }[]
}
export const addressesIn = ({ routes }: Routed): readonly string[] =>
  [
    ...new Set(routes.filter((r) => r.method !== 'ALL' || r.path === '/mcp').map((r) => `${r.method} ${r.path}`)),
  ].toSorted()
const ofFolders = (): readonly PublishedEdit[] =>
  Object.entries(folderEdits).map(([name, { does, takes, example }]) => ({
    name,
    does,
    role: 'editor',
    refuses: [],
    input: takes,
    example,
  }))
export function describeAll(
  contract: Contract,
  version: string,
  types: Registry,
  speaks: readonly string[],
  isSaid: (edit: EditListing) => boolean = (e) => e.isSaid,
): unknown {
  const edits = new Map(
    [...types].map(([type, { edits: all }]) => [
      type,
      all
        .filter((e) => e.role !== 'owner' && isSaid(e))
        .map(({ name, says, role, refuses, input, example }): PublishedEdit => ({
          name,
          does: says,
          role,
          refuses,
          input,
          example,
        })),
    ]),
  )
  return contract.describe(
    { version, speaks },
    new Map([
      ...edits,
      ['folder', ofFolders()],
      [
        'file',
        [
          {
            name: renaming.name,
            does: renaming.does,
            role: 'editor',
            refuses: [],
            input: renaming.takes,
            example: renaming.example,
          },
        ],
      ],
    ]),
  )
}
