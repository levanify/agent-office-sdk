import type { ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import type { Entry } from '../connection/library.ts'
import { Loads, Nothing } from '../controls/loads.tsx'
import { useConnection, useMe, useOffice } from '../hooks/use-office.ts'
import { FolderInside } from './folder-inside.tsx'

export function FilesScreen({ folder }: { readonly folder: string | undefined }): ReactNode {
  const { library } = useConnection(), office = useOffice(), me = useMe()
  if (folder === undefined) {
    return <Loads from={library.workspaces} says="Getting your files" lines={8}>{(spaces) => {
      const first: Entry | undefined = spaces.find((space) => space.id === me?.myFiles) ?? spaces[0]
      return first === undefined ? <Nothing title="There is no workspace yet"><p>An administrator of your organisation can add you to one</p></Nothing> : <FolderInside key={first.id} path={[first]} />
    }}</Loads>
  }
  return <Loads key={folder} from={library.path.of(folder)} says="Getting the folder" lines={8}>{(path) => path.length === 0
    ? <Nothing title="This folder is not here"><p>It may have been moved to the bin, or you have no access to it</p><Press says="Go to my files" look="plain" onPress={() => { office.show({ at: 'files' }) }} /></Nothing>
    : <FolderInside path={path} />}</Loads>
}
