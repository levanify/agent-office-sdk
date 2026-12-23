import { Activity, lazy, Suspense, useState, type ComponentType, type ReactNode } from 'react'
import { IconPress, Press } from '@office/draw/editor'
import type { Me } from '../connection/person-pages.ts'
import type { Screen } from '../connection/office.ts'
import { later } from '../controls/later.tsx'
import { Nothing, Trouble, Waiting } from '../controls/loads.tsx'
import { BinScreen, SharedScreen } from '../files/bin-screen.tsx'
import { SearchScreen } from '../files/search-screen.tsx'
import { FilesScreen } from '../files/files-screen.tsx'
import { standsBefore } from '../hooks/page.ts'
import { useConnection, useOffice, useOfficeView } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'
import { ApprovalQuestion, ApprovalScreen } from '../review/approval.tsx'
import { LeavingQuestion } from './leaving-question.tsx'
import { Rail, SearchBox } from './rail.tsx'
import { TabStrip } from './tab-strip.tsx'

const FileScreen = lazy(() => later(() => import('./when-a-file-opens.ts').then((its) => its.FileScreen)))
const SettingsScreen = lazy(() => later(() => import('./other-screens.ts').then((its) => its.SettingsScreen)))
const DraftScreen = lazy(() => later(() => import('./other-screens.ts').then((its) => its.DraftScreen)))
const ChooseOrganisation = lazy(() => later(() => import('./other-screens.ts').then((its) => its.ChooseOrganisation)))

export interface WorkspaceProps {
  readonly files: boolean
  readonly signIn: ComponentType<{ readonly again: boolean; readonly why: string | undefined }> | undefined
}
export function Workspace({ files, signIn: SignIn }: WorkspaceProps): ReactNode {
  const { session } = useConnection(),
    office = useOffice(),
    signed = useStore(session)
  switch (signed.state) {
    case 'asking':
      return (
        <div className="ao-shell">
          <main className="ao-main">
            <Waiting says="Getting your files" lines={8} />
          </main>
        </div>
      )
    case 'in':
      return <Kept me={signed.me} files={files} ownApp={SignIn !== undefined} />
    case 'unreachable':
      return (
        <Kept me={signed.was} files={files} ownApp={SignIn !== undefined}>
          <Nothing title="The server cannot be reached">
            <Trouble
              failure={signed.failure}
              onAgain={() => {
                void session.again()
              }}
            />
          </Nothing>
        </Kept>
      )
    case 'choosing':
      return (
        <Kept me={signed.was} files={files} ownApp={SignIn !== undefined}>
          <Suspense fallback={<Waiting says="Getting your organisations" />}>
            <ChooseOrganisation arrival={signed.arrival} />
          </Suspense>
        </Kept>
      )
    case 'out':
      return (
        <Kept me={signed.was} files={files} ownApp={SignIn !== undefined}>
          {SignIn !== undefined ? (
            <SignIn again={signed.was !== undefined} why={signed.why} />
          ) : (
            <div className="ao-sign-in">
              <h1>{signed.was === undefined ? 'You are not signed in' : 'Your session has ended'}</h1>
              {signed.why !== undefined ? (
                <p className="ao-hint">{signed.why}.</p>
              ) : signed.was === undefined ? null : (
                <p className="ao-hint">What you typed is kept here, and is saved after you sign in.</p>
              )}
              {office.settings.signIn === undefined ? (
                <p className="ao-hint">Sign in to this site again</p>
              ) : (
                <Press says="Sign in" look="main" onPress={office.renew} />
              )}
            </div>
          )}
        </Kept>
      )
  }
}
function Kept({
  me,
  files,
  ownApp,
  children,
}: {
  readonly me: Me | undefined
  readonly files: boolean
  readonly ownApp: boolean
  readonly children?: ReactNode
}): ReactNode {
  const waits = children !== undefined
  return (
    <>
      {me === undefined ? null : (
        <div className="ao-kept" inert={waits}>
          <Inside key={me.person.id} me={me} files={files} ownApp={ownApp} />
        </div>
      )}
      {waits ? (
        <div ref={standsBefore} className="ao-door" data-over={me === undefined ? undefined : 'yes'}>
          {children}
        </div>
      ) : null}
    </>
  )
}
function Inside({
  me,
  files,
  ownApp,
}: {
  readonly me: Me
  readonly files: boolean
  readonly ownApp: boolean
}): ReactNode {
  const office = useOffice(),
    { screen, recent } = useOfficeView(),
    [rail, setRail] = useState<boolean | undefined>(undefined),
    here = screen.at === 'file' ? screen.id : undefined
  return (
    <div
      className="ao-shell"
      data-rail={files ? (rail === undefined ? undefined : rail ? 'shown' : 'hidden') : 'never'}
    >
      {files ? <Rail me={me} ownApp={ownApp} /> : null}
      <main className="ao-main">
        <TabStrip
          rail={rail}
          onRail={() => {
            setRail(rail === false)
          }}
          places={[
            {
              says: 'Files',
              icon: 'folder',
              onPress: () => {
                office.show({ at: 'files' })
              },
            },
            {
              says: 'Shared with me',
              icon: 'people',
              onPress: () => {
                office.show({ at: 'shared' })
              },
            },
            {
              says: 'Bin',
              icon: 'bin',
              onPress: () => {
                office.show({ at: 'bin' })
              },
            },
            {
              says: 'Settings',
              icon: 'settings',
              lineAbove: true,
              onPress: () => {
                office.show({ at: 'settings' })
              },
            },
          ]}
        />
        {me.notice === undefined ? null : (
          <ul className="ao-notices" role="status">
            <li>{me.notice}</li>
          </ul>
        )}
        {recent.map((id) => (
          <Activity key={id} mode={id === here ? 'visible' : 'hidden'}>
            <Suspense fallback={<Waiting says="Opening the file" lines={10} />}>
              <FileScreen id={id} />
            </Suspense>
          </Activity>
        ))}
        {here === undefined ? (
          <div className="ao-screen">
            <div className="ao-narrow-search">
              <SearchBox />
            </div>
            <Suspense fallback={<Waiting says="Opening this page" lines={8} />}>
              <Shown screen={screen} me={me} />
            </Suspense>
          </div>
        ) : null}
      </main>
      <ApprovalQuestion />
      <LeavingQuestion />
      <Sayings />
    </div>
  )
}
function Shown({ screen, me }: { readonly screen: Screen; readonly me: Me }): ReactNode {
  switch (screen.at) {
    case 'files':
      return <FilesScreen folder={screen.folder} />
    case 'search':
      return <SearchScreen query={screen.query} />
    case 'bin':
      return <BinScreen />
    case 'shared':
      return <SharedScreen />
    case 'review':
      return <DraftScreen file={screen.file} draft={screen.draft} />
    case 'approval':
      return <ApprovalScreen id={screen.id} />
    case 'settings':
      return <SettingsScreen me={me} />
    case 'file':
      return null
  }
}
function WayBack({ go }: { readonly go: (() => void) | undefined }): ReactNode {
  return go === undefined ? null : <Press says="Undo" onPress={go} />
}
function Sayings(): ReactNode {
  const { sayings, waysBack } = useConnection(),
    now = useStore(sayings),
    back = useStore(waysBack)
  return (
    <ul className="ao-sayings" role="status">
      {now.map((saying) => (
        <li key={saying.id}>
          <span>{saying.message}</span>
          <WayBack go={back.get(saying.id)} />
          <IconPress
            says="Close this message"
            icon="close"
            onPress={() => {
              sayings.put(now.filter((s) => s.id !== saying.id))
            }}
          />
        </li>
      ))}
    </ul>
  )
}
