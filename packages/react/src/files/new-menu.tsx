import type { DelimitedInput } from '@office/core'
import { lazy, Suspense, useState, type ReactNode } from 'react'
import { Menu } from '@office/draw/editor'
import { useStore } from '../hooks/use-store.ts'
import { icons } from '../controls/kind-icon.tsx'
import { kindNames } from '../controls/kind-names.ts'
import { acceptedEndings, editorKinds, type EditorKind } from '../connection/library.ts'
import { AskName } from '../controls/ask-name.tsx'
import { laterQuestion } from '../controls/later-question.tsx'
import { Soon } from '../controls/soon.tsx'
import { previewInWords, previewTag } from '../controls/preview.tsx'
import { filesChosen } from '../hooks/page.ts'
import { useConnection, useOffice } from '../hooks/use-office.ts'

const WorksheetText = lazy(() =>
  laterQuestion(() => import('../controls/worksheet-text.tsx').then((its) => its.WorksheetText)),
)
type Making = EditorKind | 'folder'

export function NewMenu({
  into,
  off,
  onFiles,
}: {
  readonly into: string | undefined
  readonly off?: boolean
  readonly onFiles: (files: readonly File[], settings?: DelimitedInput) => void
}): ReactNode {
  const { library, prepare } = useConnection(),
    office = useOffice(),
    [textSettings, setTextSettings] = useState(false),
    [making, setMaking] = useState<Making | undefined>(undefined)
  const creation = useStore(library.creation)
  const additional = creation.state === 'ready' ? creation.value : []
  const available = editorKinds.filter(
    (kind) => kind !== 'pdf' && ((kind !== 'board' && kind !== 'records') || additional.includes(kind)),
  )
  const start = (what: Making) => (): void => {
    setMaking(what)
    if (what !== 'folder') prepare(what)
  }
  const make = async (what: Making, name: string): Promise<void> => {
    const id = await library.create(what, name, into)
    if (id !== undefined && what !== 'folder') office.open(id)
  }
  return (
    <>
      <Menu
        says="New"
        icon="plus"
        shown="New"
        look="main"
        off={off}
        items={[
          ...available.map((kind) => ({
            says: kindNames[kind],
            icon: icons[kind],
            tag: previewTag(kind),
            onPress: start(kind),
          })),
          { says: 'Folder', icon: 'folder', lineAbove: true, onPress: start('folder') },
          {
            says: 'Upload files',
            icon: 'upload',
            lineAbove: true,
            onPress: () => {
              filesChosen(acceptedEndings(additional), onFiles)
            },
          },
          { says: 'Import worksheet text', icon: 'upload', onPress: () => setTextSettings(true) },
        ]}
      />
      {textSettings ? (
        <Suspense fallback={<Soon onLeave={() => setTextSettings(false)} />}>
          <WorksheetText
            purpose="import"
            onLeave={() => setTextSettings(false)}
            chooseSettings={(format, settings) =>
              filesChosen('.csv,.tsv', (files) =>
                onFiles(files, { ...settings, delimiter: format === 'tsv' ? 'tab' : 'comma' }),
              )
            }
          />
        </Suspense>
      ) : null}
      {making === undefined ? null : (
        <AskName
          title={`New ${making}`}
          label="Name"
          initialName={making === 'folder' ? 'New folder' : `Untitled ${making}`}
          go="Create"
          about={previewInWords(making)}
          most={making === 'folder' ? 100 : 255}
          onName={(name) => make(making, name)}
          onLeave={() => {
            setMaking(undefined)
          }}
        />
      )}
    </>
  )
}
