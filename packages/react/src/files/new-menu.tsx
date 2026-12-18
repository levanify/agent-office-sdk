import { useState, type ReactNode } from 'react'
import { Menu } from '@office/draw/editor'
import type { FileKind } from '@office/core'
import { acceptedEndings } from '../connection/library.ts'
import { AskName } from '../controls/ask-name.tsx'
import { filesChosen } from '../hooks/page.ts'
import { useConnection, useOffice } from '../hooks/use-office.ts'

type Making = FileKind | 'folder'
const words: Readonly<Record<Making, string>> = { spreadsheet: 'New spreadsheet', deck: 'New deck', document: 'New document', folder: 'New folder' }
const firstNames: Readonly<Record<Making, string>> = { spreadsheet: 'Untitled spreadsheet', deck: 'Untitled deck', document: 'Untitled document', folder: 'New folder' }

export function NewMenu({ into, off, onFiles }: { readonly into: string | undefined; readonly off?: boolean; readonly onFiles: (files: readonly File[]) => void }): ReactNode {
  const { library, prepare } = useConnection(), office = useOffice(), [making, setMaking] = useState<Making | undefined>(undefined)
  const start = (what: Making) => (): void => { setMaking(what); if (what !== 'folder') prepare(what) }
  const make = async (what: Making, name: string): Promise<void> => {
    const id = await library.create(what, name, into)
    if (id !== undefined && what !== 'folder') office.open(id)
  }
  return <>
    <Menu says="New" icon="plus" shown="New" look="main" off={off} items={[
      { says: 'Spreadsheet', icon: 'sheet', onPress: start('spreadsheet') }, { says: 'Deck', icon: 'deck', onPress: start('deck') }, { says: 'Document', icon: 'doc', onPress: start('document') },
      { says: 'Folder', icon: 'folder', lineAbove: true, onPress: start('folder') }, { says: 'Upload files', icon: 'upload', lineAbove: true, onPress: () => { filesChosen(acceptedEndings(), onFiles) } },
    ]} />
    {making === undefined ? null : <AskName title={words[making]} label="Name" initialName={firstNames[making]} go="Create" most={making === 'folder' ? 100 : 255} onName={(name) => make(making, name)} onLeave={() => { setMaking(undefined) }} />}
  </>
}
